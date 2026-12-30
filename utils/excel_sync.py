"""
utils/excel_sync.py
Agreement Excel Sync, MD5 Change Detection, Diff Detection, Strict Header Validation,
Work Order History Persistence, and Professional Arabic RTL Excel Export (openpyxl).
All persistent files, caches, and logs are stored strictly inside `<project_root>/data/`.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import os
import re
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd


# ═════════════════════════════════════════════════════════════════════════════
# File Paths & Constants (Strictly scoped to <project_root>/data/)
# ═════════════════════════════════════════════════════════════════════════════

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(_PROJECT_ROOT, "data")

DEFAULT_EXCEL_PATH = os.path.join(DATA_DIR, "agreement.xlsx")
JSON_CACHE_PATH = os.path.join(DATA_DIR, "agreement_cache.json")
HASH_FILE_PATH = os.path.join(DATA_DIR, "agreement.hash")
UPLOAD_META_PATH = os.path.join(DATA_DIR, "agreement_upload_meta.json")
WO_HISTORY_PATH = os.path.join(DATA_DIR, "wo_history.json")

CANONICAL_COLS = ["Item_Code", "Description", "Unit", "Unit_Price"]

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
    "رقم", "كود", "بند", "توصيف", "وصف", "بيان", "وحدة", "الوحدة", "سعر", "فئة", "الفئة",
}

FORBIDDEN_UPLOAD_COLS = {
    "req. quantity", "req quantity", "required quantity", "required quntity",
    "req. qty", "req qty", "estimated cost", "select",
}


def ensure_data_dir() -> None:
    os.makedirs(DATA_DIR, exist_ok=True)


def compute_file_md5(file_path: str) -> str:
    h = hashlib.md5()
    with open(file_path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def clean_cell_str(val: Any) -> str:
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
    s = clean_cell_str(val)
    if re.fullmatch(r"\d+\.0+", s):
        return s.split(".")[0]
    return s


def clean_float(val: Any, default: float = 0.0) -> float:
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


def norm_header_for_match(h: Any) -> str:
    """Normalize a column header for comparison: ignore letter case and all whitespace."""
    return re.sub(r"\s+", "", str(h or "").strip().lower())


_FORBIDDEN_UPLOAD_COLS_NORM = {norm_header_for_match(c) for c in FORBIDDEN_UPLOAD_COLS}


def get_excel_sheet_info(excel_path: str) -> Tuple[List[Tuple[str, str]], str]:
    """
    Inspect workbook sheets and return:
    - list of (sheet_name, display_label)
    - active_sheet_name (workbook's active sheet, fallback to first sheet)
    """
    if not excel_path or not os.path.exists(excel_path):
        return [], ""
    try:
        import openpyxl

        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        sheet_names = list(wb.sheetnames)
        active_name = wb.active.title if wb.active is not None else (sheet_names[0] if sheet_names else "")
        info: List[Tuple[str, str]] = []
        for sname in sheet_names:
            ws = wb[sname]
            title_hint = ""
            for _, row in enumerate(ws.iter_rows(min_row=1, max_row=4, values_only=True)):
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


def resolve_column_roles(df: pd.DataFrame) -> Dict[str, Any]:
    """
    Dynamically identify semantic column roles (code, description, unit, price columns)
    while keeping the DataFrame's EXACT original Excel column headers intact.
    """
    cols = [c for c in df.columns if not str(c).startswith("_") and c not in ("Select", "Req. Quantity", "اختيار", "الكمية المطلوبة")]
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
    """
    Clean cell values while preserving the DataFrame's EXACT Excel column names and row order.
    """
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


def read_excel_sheet_exact(
    excel_path: str,
    sheet_name: Optional[str] = None,
) -> Tuple[pd.DataFrame, str]:
    """
    Read an Excel sheet while automatically detecting the real header row,
    dropping completely empty leading/trailing columns & rows, and preserving
    the EXACT column header names from the Excel sheet.
    """
    import openpyxl

    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet_names = list(wb.sheetnames)
    if not sheet_names:
        wb.close()
        return pd.DataFrame(), ""

    if sheet_name and sheet_name in sheet_names:
        target_sheet = sheet_name
    elif wb.active is not None and wb.active.title in sheet_names:
        target_sheet = wb.active.title
    else:
        target_sheet = sheet_names[0]

    ws = wb[target_sheet]
    raw_rows: List[List[Any]] = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()

    hdr_idx = _detect_header_row_index(raw_rows)
    if hdr_idx is None:
        return pd.DataFrame(), target_sheet

    hdr_row = raw_rows[hdr_idx]
    data_rows = raw_rows[hdr_idx + 1:]

    max_cols = max([len(hdr_row)] + [len(r) for r in data_rows] if data_rows else [len(hdr_row)])

    active_col_indices: List[int] = []
    for c_idx in range(max_cols):
        h_val = clean_cell_str(hdr_row[c_idx]) if c_idx < len(hdr_row) else ""
        has_data = any(
            (c_idx < len(r) and clean_cell_str(r[c_idx]) != "")
            for r in data_rows
        )
        if h_val or has_data:
            active_col_indices.append(c_idx)

    if not active_col_indices:
        return pd.DataFrame(), target_sheet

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

    df = pd.DataFrame(records, columns=exact_headers)
    return clean_exact_dataframe(df), target_sheet


def build_unique_key_map(df: pd.DataFrame) -> Dict[str, Dict[str, Any]]:
    """
    Build an ordered key -> row dict map keyed by the detected code column (e.g. 'Item'),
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


def diff_agreement_data(old_df: pd.DataFrame, new_df: pd.DataFrame) -> pd.DataFrame:
    """
    Compare old agreement DataFrame against new agreement DataFrame using the detected
    code column as unique key (with graceful duplicate/missing code fallback).
    Returns English-only changelog DataFrame with exact Excel column names.
    """
    changelog_cols = [
        "Change Type",
        "Item",
        "Modified Column",
        "Old Value",
        "New Value",
    ]
    if old_df is None or old_df.empty:
        return pd.DataFrame(columns=changelog_cols)

    old_roles = resolve_column_roles(old_df)
    new_roles = resolve_column_roles(new_df)
    old_map = build_unique_key_map(old_df)
    new_map = build_unique_key_map(new_df)
    all_cols = list(dict.fromkeys(list(old_df.columns) + list(new_df.columns)))
    numeric_cols = old_roles["numeric_cols"] | new_roles["numeric_cols"]

    changes: List[Dict[str, str]] = []

    def _row_preview(r_dict: Dict[str, Any], roles: Dict[str, Any]) -> str:
        d_col = roles.get("desc_col")
        p_cols = roles.get("price_cols") or []
        desc_preview = clean_cell_str(r_dict.get(d_col, ""))[:90] if d_col else ""
        if p_cols:
            p_val = clean_float(r_dict.get(p_cols[0], 0.0))
            return f"{desc_preview} | {p_cols[0]}: {p_val:,.2f}"
        return desc_preview or "—"

    for key, new_row in new_map.items():
        if key not in old_map:
            changes.append({
                "Change Type": "➕ Added Item",
                "Item": key,
                "Modified Column": "Full Row",
                "Old Value": "—",
                "New Value": _row_preview(new_row, new_roles),
            })

    for key, old_row in old_map.items():
        if key not in new_map:
            changes.append({
                "Change Type": "❌ Deleted Item",
                "Item": key,
                "Modified Column": "Full Row",
                "Old Value": _row_preview(old_row, old_roles),
                "New Value": "—",
            })

    for key, new_row in new_map.items():
        if key not in old_map:
            continue
        old_row = old_map[key]
        for col in all_cols:
            if str(col).startswith("_"):
                continue
            old_v = old_row.get(col, "")
            new_v = new_row.get(col, "")
            if col in numeric_cols:
                s_old_empty = clean_cell_str(old_v) == ""
                s_new_empty = clean_cell_str(new_v) == ""
                if s_old_empty and s_new_empty:
                    continue
                f_old = round(clean_float(old_v, 0.0), 2)
                f_new = round(clean_float(new_v, 0.0), 2)
                if (s_old_empty != s_new_empty) or abs(f_old - f_new) > 1e-4:
                    changes.append({
                        "Change Type": "✏️ Modified",
                        "Item": key,
                        "Modified Column": str(col),
                        "Old Value": "—" if s_old_empty else f"{f_old:,.2f}",
                        "New Value": "—" if s_new_empty else f"{f_new:,.2f}",
                    })
            else:
                s_old = clean_cell_str(old_v)
                s_new = clean_cell_str(new_v)
                if s_old != s_new:
                    changes.append({
                        "Change Type": "✏️ Modified",
                        "Item": key,
                        "Modified Column": str(col),
                        "Old Value": s_old or "—",
                        "New Value": s_new or "—",
                    })

    return pd.DataFrame(changes, columns=changelog_cols)


def load_json_cache() -> Tuple[pd.DataFrame, str]:
    if not os.path.exists(JSON_CACHE_PATH):
        return pd.DataFrame(), ""
    try:
        with open(JSON_CACHE_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and "rows" in data:
            cols = data.get("columns") or []
            rows = data.get("rows") or []
            sheet_name = str(data.get("sheet_name") or "")
            df = pd.DataFrame(rows, columns=cols) if cols else pd.DataFrame(rows)
            return clean_exact_dataframe(df), sheet_name
        if isinstance(data, list):
            return clean_exact_dataframe(pd.DataFrame(data)), ""
    except Exception:
        pass
    return pd.DataFrame(), ""


def save_json_cache(df: pd.DataFrame, sheet_name: str = "") -> None:
    ensure_data_dir()
    clean_records = []
    for rec in df.to_dict(orient="records"):
        clean_records.append({
            k: (None if (isinstance(v, float) and pd.isna(v)) else v)
            for k, v in rec.items()
        })
    payload = {
        "sheet_name": sheet_name,
        "columns": list(df.columns),
        "rows": clean_records,
    }
    with open(JSON_CACHE_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def read_saved_hash() -> str:
    if not os.path.exists(HASH_FILE_PATH):
        return ""
    try:
        with open(HASH_FILE_PATH, "r", encoding="utf-8") as f:
            return f.read().strip()
    except Exception:
        return ""


def write_saved_hash(md5_hex: str) -> None:
    ensure_data_dir()
    with open(HASH_FILE_PATH, "w", encoding="utf-8") as f:
        f.write(md5_hex.strip())


def load_upload_meta() -> Optional[Dict[str, Any]]:
    """Return metadata of the last uploaded Agreement Excel file, or None if never uploaded."""
    if not os.path.exists(UPLOAD_META_PATH):
        return None
    try:
        with open(UPLOAD_META_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and data.get("uploaded") is True and str(data.get("md5", "")).strip():
            return data
    except Exception:
        pass
    return None


def save_upload_meta(filename: str, md5_hex: str, sheet_name: str, rows_count: int) -> None:
    """Persist metadata confirming that an Agreement Excel file was explicitly uploaded and synced."""
    ensure_data_dir()
    payload = {
        "uploaded": True,
        "filename": str(filename or "agreement.xlsx"),
        "md5": str(md5_hex or "").strip(),
        "sheet_name": str(sheet_name or ""),
        "rows_count": int(rows_count),
        "uploaded_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    with open(UPLOAD_META_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def is_uploaded_file_synced(excel_path: str) -> Tuple[bool, Optional[Dict[str, Any]], str]:
    """
    Verify that:
    1) An Agreement Excel file has been explicitly uploaded via the app,
    2) The Excel file exists on disk at `excel_path`, and
    3) Its MD5 matches the last uploaded file's MD5.
    """
    meta = load_upload_meta()
    if not meta:
        return False, None, "No Agreement Excel file has been uploaded yet."
    if not excel_path or not os.path.exists(excel_path):
        return False, meta, "The uploaded Agreement Excel file was not found on disk."
    try:
        disk_md5 = compute_file_md5(excel_path)
    except Exception:
        return False, meta, "Could not verify the uploaded Agreement Excel file on disk."
    expected_md5 = str(meta.get("md5", "")).strip()
    if not expected_md5 or disk_md5 != expected_md5:
        return False, meta, "The file on disk does not match the last uploaded Agreement Excel file."
    return True, meta, ""


def sync_agreement_excel(
    excel_path: str = DEFAULT_EXCEL_PATH,
    force: bool = False,
    sheet_name: Optional[str] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame, str, str]:
    """
    Synchronize local Excel agreement file with JSON cache using MD5 + sheet change detection.
    Preserves EXACT column headers and row order from the Excel sheet.
    Returns: (agreement_df, changelog_df, status_message, resolved_sheet_name)
    """
    ensure_data_dir()
    excel_exists = bool(excel_path) and os.path.exists(excel_path)
    cache_exists = os.path.exists(JSON_CACHE_PATH)

    if not excel_exists:
        if cache_exists:
            df_cached, cached_sheet = load_json_cache()
            return (
                df_cached,
                pd.DataFrame(),
                f"📂 Loaded from local JSON Cache ({len(df_cached)} items) — Excel file not found at specified path.",
                cached_sheet,
            )
        return (
            pd.DataFrame(),
            pd.DataFrame(),
            "⚠️ Agreement file `data/agreement.xlsx` and local cache `data/agreement_cache.json` were not found.",
            "",
        )

    sheets_info, active_sheet = get_excel_sheet_info(excel_path)
    valid_sheet_names = [s[0] for s in sheets_info]
    resolved_sheet = sheet_name if (sheet_name and sheet_name in valid_sheet_names) else active_sheet

    current_sig = f"v4::{compute_file_md5(excel_path)}::{resolved_sheet}"
    saved_sig = read_saved_hash()

    if (not force) and cache_exists and saved_sig and (current_sig == saved_sig):
        df_cached, cached_sheet = load_json_cache()
        return (
            df_cached,
            pd.DataFrame(),
            f"⚡ Data is synced & up-to-date ({len(df_cached)} items — Sheet: `{cached_sheet or resolved_sheet}` — instant load from JSON Cache).",
            cached_sheet or resolved_sheet,
        )

    old_df, old_sheet = load_json_cache() if cache_exists else (pd.DataFrame(), "")
    try:
        new_df, used_sheet = read_excel_sheet_exact(excel_path, sheet_name=resolved_sheet)
    except Exception as exc:
        if cache_exists:
            df_cached, cached_sheet = load_json_cache()
            return (
                df_cached,
                pd.DataFrame(),
                f"⚠️ Failed to read Excel file ({exc}) — loaded fallback from JSON Cache.",
                cached_sheet,
            )
        return (
            pd.DataFrame(),
            pd.DataFrame(),
            f"❌ Failed to read Excel file: {exc}",
            resolved_sheet,
        )

    same_sheet_diff = (
        cache_exists
        and (not old_df.empty)
        and (old_sheet == used_sheet)
        and (list(old_df.columns) == list(new_df.columns))
    )
    changelog_df = diff_agreement_data(old_df, new_df) if same_sheet_diff else pd.DataFrame()

    save_json_cache(new_df, sheet_name=used_sheet)
    write_saved_hash(f"v4::{compute_file_md5(excel_path)}::{used_sheet}")

    if not changelog_df.empty:
        msg = f"🔄 Agreement updated from Excel ({len(new_df)} items — Sheet: `{used_sheet}`) — {len(changelog_df)} change(s) detected."
    else:
        msg = f"✅ Synced successfully from Excel & updated local JSON Cache ({len(new_df)} items — Sheet: `{used_sheet}`)."

    return new_df, changelog_df, msg, used_sheet


# ═════════════════════════════════════════════════════════════════════════════
# Strict Upload Header Validation
# ═════════════════════════════════════════════════════════════════════════════

def extract_raw_excel_headers_from_bytes(
    file_bytes: bytes,
    sheet_name: Optional[str] = None,
) -> Tuple[List[str], str]:
    """
    Extract the RAW column headers from an uploaded .xlsx byte buffer (active sheet or specified sheet)
    WITHOUT applying header auto-corrections, so strict validation catches any header mismatch.
    """
    import openpyxl

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    sheet_names = list(wb.sheetnames)
    if not sheet_names:
        wb.close()
        return [], ""

    if sheet_name and sheet_name in sheet_names:
        target_sheet = sheet_name
    elif wb.active is not None and wb.active.title in sheet_names:
        target_sheet = wb.active.title
    else:
        target_sheet = sheet_names[0]

    ws = wb[target_sheet]
    raw_rows: List[List[Any]] = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()

    hdr_idx = _detect_header_row_index(raw_rows)
    if hdr_idx is None:
        return [], target_sheet

    hdr_row = raw_rows[hdr_idx]
    data_rows = raw_rows[hdr_idx + 1:]
    max_cols = max([len(hdr_row)] + [len(r) for r in data_rows] if data_rows else [len(hdr_row)])

    raw_headers: List[str] = []
    for c_idx in range(max_cols):
        h_val = clean_cell_str(hdr_row[c_idx]) if c_idx < len(hdr_row) else ""
        has_data = any(
            (c_idx < len(r) and clean_cell_str(r[c_idx]) != "")
            for r in data_rows
        )
        if h_val or has_data:
            raw_headers.append(h_val if h_val else f"(Empty Col {c_idx + 1})")

    return raw_headers, target_sheet


def _canonicalize_header_for_validation(header: str) -> str:
    """Apply known _HEADER_CORRECTIONS aliases and normalize for strict comparison."""
    cleaned = str(header or "").strip()
    mapped = _HEADER_CORRECTIONS.get(cleaned.lower(), cleaned)
    return norm_header_for_match(mapped)


def validate_uploaded_excel_headers(
    file_bytes: bytes,
    expected_cols: List[str],
    sheet_name: Optional[str] = None,
) -> Tuple[bool, List[str], List[str], str]:
    """
    Strictly validate that the uploaded Excel sheet's column headers match `expected_cols`
    in the exact same order (ignoring letter case, whitespace, and approved header aliases
    in `_HEADER_CORRECTIONS`), and that forbidden UI-only columns
    ('Required Quantity' / 'Req. Quantity', 'Estimated cost', 'Select') are NOT present.
    Returns: (is_valid, raw_headers_found, diff_messages, used_sheet_name)
    """
    raw_headers, used_sheet = extract_raw_excel_headers_from_bytes(file_bytes, sheet_name=sheet_name)
    if not raw_headers:
        return False, [], ["The uploaded Excel sheet appears to be empty or has no recognizable header row."], used_sheet

    forbidden_found = [
        h for h in raw_headers
        if norm_header_for_match(h) in _FORBIDDEN_UPLOAD_COLS_NORM
    ]
    exp_list = list(expected_cols)
    norm_raw = [_canonicalize_header_for_validation(h) for h in raw_headers]
    norm_exp = [_canonicalize_header_for_validation(h) for h in exp_list]

    if not forbidden_found and len(norm_raw) == len(norm_exp) and norm_raw == norm_exp:
        return True, raw_headers, [], used_sheet

    diffs: List[str] = []
    if len(raw_headers) > len(exp_list):
        diffs.append(
            f"Extra column(s) detected: Expected exactly {len(exp_list)} columns, but found {len(raw_headers)} columns. No extra columns are allowed."
        )
    elif len(raw_headers) < len(exp_list):
        diffs.append(
            f"Missing column(s): Expected exactly {len(exp_list)} columns, but found {len(raw_headers)} columns."
        )

    for fh in forbidden_found:
        diffs.append(f'Forbidden column "{fh}" must NOT exist in the uploaded Excel sheet.')

    if not forbidden_found and set(norm_raw) == set(norm_exp) and len(norm_raw) == len(norm_exp):
        diffs.append("Column names exist, but their ORDER does not match the current table.")

    max_len = max(len(exp_list), len(raw_headers))
    for i in range(max_len):
        exp_h = exp_list[i] if i < len(exp_list) else None
        got_h = raw_headers[i] if i < len(raw_headers) else None
        if exp_h is not None and got_h is not None:
            if _canonicalize_header_for_validation(exp_h) != _canonicalize_header_for_validation(got_h):
                diffs.append(f'Column {i + 1}: Expected "{exp_h}" — Found "{got_h}"')
        elif exp_h is not None:
            diffs.append(f'Column {i + 1}: Missing required column "{exp_h}"')
        elif got_h is not None and got_h not in forbidden_found:
            diffs.append(f'Column {i + 1}: Unexpected extra column "{got_h}"')

    return False, raw_headers, diffs, used_sheet


# ═════════════════════════════════════════════════════════════════════════════
# Work Order History Persistence
# ═════════════════════════════════════════════════════════════════════════════

def load_wo_history() -> List[Dict[str, Any]]:
    if not os.path.exists(WO_HISTORY_PATH):
        return []
    try:
        with open(WO_HISTORY_PATH, "r", encoding="utf-8") as f:
            loaded = json.load(f)
            return loaded if isinstance(loaded, list) else []
    except Exception:
        return []


def save_wo_history(history: List[Dict[str, Any]]) -> None:
    ensure_data_dir()
    with open(WO_HISTORY_PATH, "w", encoding="utf-8") as f:
        json.dump(history, f, ensure_ascii=False, indent=2)


_WO_DIGIT_TRANS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def _normalize_wo_digits(raw: Any) -> str:
    """Normalize Arabic-Indic/Persian digits to ASCII digits and trim whitespace."""
    if raw is None:
        return ""
    return str(raw).translate(_WO_DIGIT_TRANS).strip()


def format_wo_number_canonical(d: int, mm: int, yyyy: int, s: int) -> str:
    """Format Work Order Number segments into canonical 'D-MM-YYYY-S' string."""
    return f"{int(d)}-{int(mm):02d}-{int(yyyy):04d}-{int(s)}"


def parse_wo_number_segments(raw: Any) -> Optional[Tuple[int, int, int, int]]:
    """
    Parse a Work Order Number string into (D, MM, YYYY, S) integers if it strictly
    matches the 'D-MM-YYYY-S' structure with valid positive/calendar ranges.
    Returns None for legacy or invalid formats.
    """
    txt = _normalize_wo_digits(raw)
    if not txt:
        return None
    m = re.fullmatch(r"(\d+)\s*-\s*(\d{1,2})\s*-\s*(\d{4})\s*-\s*(\d+)", txt)
    if not m:
        return None
    try:
        d = int(m.group(1))
        mm = int(m.group(2))
        yyyy = int(m.group(3))
        s = int(m.group(4))
    except ValueError:
        return None
    if d < 1 or not (1 <= mm <= 12) or not (1000 <= yyyy <= 9999) or s < 1:
        return None
    return (d, mm, yyyy, s)


def normalize_wo_number_canonical(raw: Any) -> str:
    """Return canonical 'D-MM-YYYY-S' if parseable; otherwise stripped raw text."""
    segs = parse_wo_number_segments(raw)
    if segs is not None:
        return format_wo_number_canonical(*segs)
    return _normalize_wo_digits(raw)


def validate_wo_segment_inputs(
    d_raw: Any,
    mm_raw: Any,
    yyyy_raw: Any,
    s_raw: Any,
) -> Tuple[Optional[Tuple[int, int, int, int]], List[str]]:
    """
    Validate the 4 segmented Work Order Number inputs (D, MM, YYYY, S).
    Returns ((d, mm, yyyy, s), []) when valid, or (None, errors_list) when invalid.
    """
    d_s = _normalize_wo_digits(d_raw)
    mm_s = _normalize_wo_digits(mm_raw)
    yyyy_s = _normalize_wo_digits(yyyy_raw)
    s_s = _normalize_wo_digits(s_raw)

    errors: List[str] = []
    d_val: Optional[int] = None
    mm_val: Optional[int] = None
    yyyy_val: Optional[int] = None
    s_val: Optional[int] = None

    if not d_s or not re.fullmatch(r"\d+", d_s) or int(d_s) < 1:
        errors.append("سيريال الشهر (D) غير صالح — يجب إدخال رقم صحيح موجب (≥ 1).")
    else:
        d_val = int(d_s)

    if not mm_s or not re.fullmatch(r"\d{1,2}", mm_s) or not (1 <= int(mm_s) <= 12):
        errors.append("الشهر (MM) غير صالح — يجب إدخال شهر بين 01 و 12.")
    else:
        mm_val = int(mm_s)

    if not yyyy_s or not re.fullmatch(r"\d{4}", yyyy_s) or not (1000 <= int(yyyy_s) <= 9999):
        errors.append("السنة (YYYY) غير صالحة — يجب إدخال سنة من 4 أرقام (مثال: 2026).")
    else:
        yyyy_val = int(yyyy_s)

    if not s_s or not re.fullmatch(r"\d+", s_s) or int(s_s) < 1:
        errors.append("السيريال العام (S) غير صالح — يجب إدخال رقم صحيح موجب (≥ 1).")
    else:
        s_val = int(s_s)

    if errors or d_val is None or mm_val is None or yyyy_val is None or s_val is None:
        return (None, errors)

    return ((d_val, mm_val, yyyy_val, s_val), [])


def predict_next_wo_segments(
    history: List[Dict[str, Any]],
    ref_date: Optional[datetime.date] = None,
) -> Tuple[int, int, int, int]:
    """
    Predict default (D, MM, YYYY, S) for a new Work Order:
    - D: max D for current (MM, YYYY) + 1 (starts at 1 for a new month/year)
    - MM: current month (1..12)
    - YYYY: current 4-digit year
    - S: max S ever across all saved records + 1 (never resets across months, years, or clones)
    """
    today = ref_date or datetime.date.today()
    cur_mm = int(today.month)
    cur_yyyy = int(today.year)

    max_s_ever = 0
    max_d_cur_ym = 0
    for rec in (history or []):
        if not isinstance(rec, dict):
            continue
        segs = parse_wo_number_segments(rec.get("wo_number", ""))
        if segs is None:
            continue
        rd, rmm, ryyyy, rs = segs
        if rs > max_s_ever:
            max_s_ever = rs
        if rmm == cur_mm and ryyyy == cur_yyyy and rd > max_d_cur_ym:
            max_d_cur_ym = rd

    return (max_d_cur_ym + 1, cur_mm, cur_yyyy, max_s_ever + 1)


def check_wo_number_uniqueness(
    canonical_wo: str,
    s_val: int,
    history: List[Dict[str, Any]],
    exclude_wo_id: str = "",
) -> Tuple[Optional[str], Optional[str]]:
    """
    Check whether:
      1) the canonical full Work Order number OR its first 3 segments (D, MM, YYYY) already exist, OR
      2) global serial S already exists
    in saved history (excluding exclude_wo_id when editing an existing record).
    Returns (duplicate_full_or_prefix_wo, duplicate_s_holder_wo).
    """
    target_norm_low = normalize_wo_number_canonical(canonical_wo).lower()
    target_segs = parse_wo_number_segments(canonical_wo)
    excl = str(exclude_wo_id or "").strip()
    dup_full: Optional[str] = None
    dup_s_holder: Optional[str] = None

    for rec in (history or []):
        if not isinstance(rec, dict):
            continue
        if excl and str(rec.get("id", "")).strip() == excl:
            continue
        raw_no = str(rec.get("wo_number", "")).strip()
        if not raw_no:
            continue
        other_norm = normalize_wo_number_canonical(raw_no)
        other_segs = parse_wo_number_segments(raw_no)
        if dup_full is None:
            if other_norm.lower() == target_norm_low:
                dup_full = other_norm
            elif target_segs is not None and other_segs is not None and other_segs[:3] == target_segs[:3]:
                dup_full = other_norm
        if dup_s_holder is None and other_segs is not None and other_segs[3] == int(s_val):
            dup_s_holder = other_norm

    return (dup_full, dup_s_holder)


def check_wo_backdated(
    mm: int,
    yyyy: int,
    history: List[Dict[str, Any]],
    exclude_wo_id: str = "",
) -> Tuple[bool, Optional[Tuple[int, int]], str]:
    """
    Check if (MM, YYYY) is strictly earlier than the latest saved record's (MM, YYYY).
    Returns (is_backdated, latest_mm_yyyy_tuple, latest_wo_number).
    """
    excl = str(exclude_wo_id or "").strip()
    latest_ym_key: Optional[Tuple[int, int]] = None  # (yyyy, mm)
    latest_s = -1
    latest_wo_no = ""

    for rec in (history or []):
        if not isinstance(rec, dict):
            continue
        if excl and str(rec.get("id", "")).strip() == excl:
            continue
        raw_no = str(rec.get("wo_number", "")).strip()
        segs = parse_wo_number_segments(raw_no)
        if segs is None:
            continue
        _, rmm, ryyyy, rs = segs
        ym_key = (ryyyy, rmm)
        if latest_ym_key is None or ym_key > latest_ym_key or (ym_key == latest_ym_key and rs >= latest_s):
            latest_ym_key = ym_key
            latest_s = rs
            latest_wo_no = format_wo_number_canonical(*segs)

    if latest_ym_key is None:
        return (False, None, "")

    is_backdated = (int(yyyy), int(mm)) < latest_ym_key
    return (is_backdated, (latest_ym_key[1], latest_ym_key[0]), latest_wo_no)


def suggest_next_wo_number(
    history: List[Dict[str, Any]],
    ref_date: Optional[datetime.date] = None,
) -> str:
    """
    Suggest the next canonical Work Order number 'D-MM-YYYY-S':
    - D: next monthly serial for current (MM, YYYY)
    - MM: current month with leading zero (01-12)
    - YYYY: current 4-digit year
    - S: max_s_ever + 1 (globally monotonic, never resetting across months/years/clones)
    """
    d, mm, yyyy, s = predict_next_wo_segments(history, ref_date=ref_date)
    return format_wo_number_canonical(d, mm, yyyy, s)


# ═════════════════════════════════════════════════════════════════════════════
# Professional RTL Excel Export (openpyxl)
# ═════════════════════════════════════════════════════════════════════════════

def _sanitize_excel_text(val: Any) -> str:
    """Neutralize leading Excel formula characters while keeping normal punctuation like '—' intact."""
    s = str(val if val is not None else "")
    if s and s[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + s
    return s


def _audit_wo_export_metadata(metadata: Optional[Dict[str, Any]]) -> Dict[str, str]:
    """
    Audit and normalize Work Order metadata against the canonical Data Contract
    before PDF/Excel export:
      - Strictly segregates `project_site` (Project Name) and `location` (Location).
      - Maps `contractor` strictly to the canonical `Contractor` entity (no Company alias).
      - Ensures all expected Work Order fields exist with sanitized values.
    """
    raw = metadata if isinstance(metadata, dict) else {}
    _raw_type = _sanitize_excel_text(raw.get("type") or raw.get("classification") or "")
    if _raw_type == "لم يتم اختيار نوع":
        _raw_type = ""
    return {
        "wo_number": _sanitize_excel_text(raw.get("wo_number", "")) or "—",
        "issue_date": _sanitize_excel_text(raw.get("issue_date", "")) or "—",
        "project_site": _sanitize_excel_text(raw.get("project_site", "")) or "—",
        "contractor": _sanitize_excel_text(raw.get("contractor", "")) or "—",
        "location": _sanitize_excel_text(raw.get("location", "")) or "—",
        "type": _raw_type or "—",
        "duration": _sanitize_excel_text(raw.get("duration", "")) or "—",
        "work_description": _sanitize_excel_text(raw.get("work_description", "")) or "—",
        "notes": _sanitize_excel_text(raw.get("notes", "")),
    }


def _get_export_logo_path() -> Optional[Any]:
    """
    Resolve the bundled NORPETCO logo path relative to this module so Local
    (Windows) and Deployed (Linux) exports always find the exact same asset.
    """
    from pathlib import Path

    logo_path = Path(__file__).resolve().parent.parent / "assets" / "norpetco_logo.png"
    return logo_path if logo_path.is_file() else None


def _apply_excel_title_banner_with_logo(
    ws: Any,
    *,
    title_text: str,
    total_cols: int,
    title_font: Any,
    navy_fill: Any,
    row_height: float = 46.0,
    logo_cols: int = 2,
) -> None:
    """
    Render Row 1 Title Banner with the embedded company logo inside A1:B1
    and the centered dark-navy title across C1:<last_col>1 on a clean white
    letterhead background, preserving all downstream row indices and formulas.
    """
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    logo_path = _get_export_logo_path()
    navy_side = Side(border_style="medium", color="0F172A")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    dark_title_font = Font(
        name=getattr(title_font, "name", "Calibri") or "Calibri",
        size=getattr(title_font, "size", 15) or 15,
        bold=True,
        color="0F172A",
    )

    attached = False
    if logo_path is not None and total_cols > logo_cols:
        try:
            from openpyxl.drawing.image import Image as XLImage
            from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
            from openpyxl.drawing.xdr import XDRPositiveSize2D
            from openpyxl.utils.units import pixels_to_EMU

            xl_img = XLImage(str(logo_path))
            orig_w = float(getattr(xl_img, "width", 177) or 177)
            orig_h = float(getattr(xl_img, "height", 58) or 58)
            ratio = orig_w / max(orig_h, 1.0)

            target_h_px = 46
            target_w_px = int(round(target_h_px * ratio))
            if target_w_px > 152:
                target_w_px = 152
                target_h_px = max(24, int(round(target_w_px / ratio)))

            xl_img.width = target_w_px
            xl_img.height = target_h_px

            # Row height in px (~row_height * 96 / 72); center vertically with subtle left padding
            row_h_px = row_height * (96.0 / 72.0)
            offset_y_px = max(3, int(round((row_h_px - target_h_px) / 2.0)))
            offset_x_px = 8

            xl_img.anchor = OneCellAnchor(
                _from=AnchorMarker(
                    col=0,
                    colOff=pixels_to_EMU(offset_x_px),
                    row=0,
                    rowOff=pixels_to_EMU(offset_y_px),
                ),
                ext=XDRPositiveSize2D(
                    cx=pixels_to_EMU(target_w_px),
                    cy=pixels_to_EMU(target_h_px),
                ),
            )

            # Logo cells (A1:B1) — clean white letterhead with bottom accent border
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=logo_cols)
            for ci in range(1, logo_cols + 1):
                c_logo = ws.cell(row=1, column=ci)
                c_logo.fill = white_fill
                c_logo.border = Border(bottom=navy_side)

            # Title cells (C1:<total_cols>1) — clean white background with dark bold title
            ws.merge_cells(start_row=1, start_column=logo_cols + 1, end_row=1, end_column=total_cols)
            t_cell = ws.cell(row=1, column=logo_cols + 1, value=title_text)
            t_cell.font = dark_title_font
            t_cell.fill = white_fill
            t_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
            for ci in range(logo_cols + 1, total_cols + 1):
                c_t = ws.cell(row=1, column=ci)
                c_t.fill = white_fill
                c_t.border = Border(bottom=navy_side)

            ws.add_image(xl_img)
            ws.row_dimensions[1].height = row_height
            attached = True
        except Exception:
            attached = False

    if not attached:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
        t_cell = ws.cell(row=1, column=1, value=title_text)
        t_cell.font = dark_title_font
        t_cell.fill = white_fill
        t_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
        for ci in range(1, total_cols + 1):
            c_t = ws.cell(row=1, column=ci)
            c_t.fill = white_fill
            c_t.border = Border(bottom=navy_side)
        ws.row_dimensions[1].height = 34


def _build_pdf_title_banner_with_logo(
    title_paragraph_factory: Any,
    *,
    title_text: str,
    usable_w: float,
    bold_font: str,
    font_size: float,
    navy_bg: Any,
) -> Any:
    """
    Build a ReportLab Title Banner Table with the bundled NORPETCO logo on the
    left and dark-navy title text on a clean white letterhead background.
    """
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.units import mm
    from reportlab.platypus import Image as RLImage, Table, TableStyle

    logo_path = _get_export_logo_path()
    if logo_path is not None:
        try:
            from PIL import Image as PILImage

            with PILImage.open(str(logo_path)) as pil_im:
                orig_w, orig_h = pil_im.size
            ratio = float(orig_w) / max(float(orig_h), 1.0)
        except Exception:
            ratio = 177.0 / 58.0

        try:
            max_logo_h = 12.5 * mm
            max_logo_w = 38.5 * mm
            logo_h = max_logo_h
            logo_w = logo_h * ratio
            if logo_w > max_logo_w:
                logo_w = max_logo_w
                logo_h = logo_w / ratio

            logo_col_w = 44.0 * mm
            title_col_w = usable_w - logo_col_w
            logo_flowable = RLImage(str(logo_path), width=logo_w, height=logo_h)
            logo_flowable.hAlign = "CENTER"

            title_p = title_paragraph_factory(
                title_text,
                font=bold_font,
                size=font_size,
                color=navy_bg,
                align=TA_CENTER,
                col_w=title_col_w,
            )
            tbl = Table([[logo_flowable, title_p]], colWidths=[logo_col_w, title_col_w])
            tbl.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
                        ("LINEBELOW", (0, 0), (-1, -1), 1.4, navy_bg),
                        ("ALIGN", (0, 0), (0, 0), "CENTER"),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("TOPPADDING", (0, 0), (0, 0), 2),
                        ("BOTTOMPADDING", (0, 0), (0, 0), 5),
                        ("LEFTPADDING", (0, 0), (0, 0), 4),
                        ("RIGHTPADDING", (0, 0), (0, 0), 4),
                        ("TOPPADDING", (1, 0), (1, 0), 3),
                        ("BOTTOMPADDING", (1, 0), (1, 0), 5),
                        ("LEFTPADDING", (1, 0), (1, 0), 8),
                        ("RIGHTPADDING", (1, 0), (1, 0), 8),
                    ]
                )
            )
            return tbl
        except Exception:
            pass

    title_tbl = Table(
        [
            [
                title_paragraph_factory(
                    title_text,
                    font=bold_font,
                    size=font_size,
                    color=navy_bg,
                    align=TA_CENTER,
                    col_w=usable_w,
                )
            ]
        ],
        colWidths=[usable_w],
    )
    title_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.white),
                ("LINEBELOW", (0, 0), (-1, -1), 1.4, navy_bg),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ]
        )
    )
    return title_tbl


def export_wo_to_excel(
    metadata: Dict[str, Any],
    items_df: pd.DataFrame,
) -> bytes:
    """
    Generate a professionally formatted LTR .xlsx Work Order file using openpyxl,
    with English LTR alignment for Work Description and auto-fitted column widths
    and row heights so no text is ever clipped or hidden.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    def _visual_len(text: str) -> float:
        s = str(text or "")
        total = 0.0
        for ch in s:
            if "\u0600" <= ch <= "\u06FF" or "\u0750" <= ch <= "\u077F":
                total += 1.15
            elif ch.isupper():
                total += 1.08
            else:
                total += 1.0
        return total

    def _max_line_visual_len(text: str) -> float:
        s = str(text or "")
        if not s:
            return 0.0
        return max((_visual_len(part) for part in s.splitlines()), default=0.0)

    def _estimate_wrapped_lines(text: str, col_width: float) -> int:
        s = str(text or "")
        if not s:
            return 1
        eff_w = max(8.0, float(col_width) - 3.0)
        lines = 0
        for part in (s.splitlines() or [""]):
            vlen = _visual_len(part)
            lines += max(1, int((vlen + eff_w - 0.01) // eff_w))
        return max(1, lines)

    wb = Workbook()
    wb.properties.title = "Petromaint Agreement and Work Orders {CSA}"
    ws = wb.active
    ws.title = "Work Order"
    # Left-to-Right (LTR) page layout
    ws.views.sheetView[0].rightToLeft = False
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    navy_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    sub_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    meta_lbl_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    meta_val_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    zebra_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    total_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    sig_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    title_font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    meta_lbl_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    meta_val_font = Font(name="Calibri", size=11, bold=False, color="0F172A")
    body_font = Font(name="Calibri", size=10.5, color="0F172A")
    bold_font = Font(name="Calibri", size=11, bold=True, color="065F46")
    sig_font = Font(name="Calibri", size=10.5, bold=True, color="1E293B")

    thin = Side(border_style="thin", color="94A3B8")
    med = Side(border_style="medium", color="1E3A8A")
    dbl = Side(border_style="double", color="065F46")

    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=thin, right=thin, top=med, bottom=med)
    total_border = Border(left=thin, right=thin, top=med, bottom=dbl)

    # Row 1: Title Banner with embedded NORPETCO logo (8 columns: A..H)
    _apply_excel_title_banner_with_logo(
        ws,
        title_text="Petromaint Agreement and Work Orders {CSA}",
        total_cols=8,
        title_font=title_font,
        navy_fill=navy_fill,
        row_height=46.0,
        logo_cols=2,
    )

    # Prepare Metadata Block (Rows 3+) — Audited against canonical Work Order Data Contract
    audited_meta = _audit_wo_export_metadata(metadata)
    meta_pairs = [
        ("رقم أمر الشغل (W.O No.):", audited_meta["wo_number"],
         "تاريخ الإصدار (Issued Date):", audited_meta["issue_date"]),
        ("اسم المشروع (Project Name):", audited_meta["project_site"],
         "مدة التنفيذ (Duration):", audited_meta["duration"]),
        ("المقاول (Contractor):", audited_meta["contractor"],
         "عدد البنود (Items Count):", str(len(items_df))),
        ("Location:", audited_meta["location"],
         "Type:", audited_meta["type"]),
        ("وصف الأعمال (Work Description):", audited_meta["work_description"], "", ""),
    ]
    if audited_meta["notes"]:
        meta_pairs.append(("ملاحظات (Notes):", audited_meta["notes"], "", ""))

    # Table Header definition
    hdr_row = 3 + len(meta_pairs) + 1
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

    # Pre-compute dynamic column widths so NO text is clipped or hidden in any column
    col_widths: Dict[int, float] = {
        1: 10.0,
        2: 20.0,
        3: 54.0,
        4: 14.0,
        5: 20.0,
        6: 18.0,
        7: 18.0,
        8: 22.0,
    }

    # Ensure column widths cover table headers
    for col_idx, text in enumerate(headers, start=1):
        needed = _max_line_visual_len(text) + 5.0
        if col_idx == 3:
            col_widths[col_idx] = max(col_widths[col_idx], min(68.0, needed))
        else:
            col_widths[col_idx] = max(col_widths[col_idx], needed)

    # Pre-parse table rows to size columns before computing wrapped row heights
    parsed_rows = []
    grand_total = 0.0
    for seq_idx, (_, r) in enumerate(items_df.iterrows(), start=1):
        qty = round(clean_float(r.get("W.O Qty", 0.0)), 2)
        u_price = round(clean_float(r.get("Unit_Price", 0.0)), 2)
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
        parsed_rows.append(vals)

        for col_idx, val in enumerate(vals, start=1):
            if col_idx in (6, 7, 8):
                disp_str = f"{float(val):,.2f}"
            else:
                disp_str = str(val)
            needed = _max_line_visual_len(disp_str) + 5.0
            if col_idx == 3:
                # Description wraps cleanly across lines; widen up to 68 chars for readability
                col_widths[col_idx] = max(col_widths[col_idx], min(68.0, needed))
            else:
                col_widths[col_idx] = max(col_widths[col_idx], needed)

    # Ensure Column 8 covers Grand Total & metadata v2 values without clipping
    col_widths[8] = max(col_widths[8], _visual_len(f"{grand_total:,.2f}") + 6.0)
    for l1, v1, l2, v2 in meta_pairs:
        if l2:
            col_widths[8] = max(col_widths[8], _max_line_visual_len(v2) + 5.0)
        # Ensure merged A..B (cols 1+2) comfortably fits l1 without clipping
        needed_l1 = _max_line_visual_len(l1) + 5.0
        if (col_widths[1] + col_widths[2]) < needed_l1:
            col_widths[2] += needed_l1 - (col_widths[1] + col_widths[2])
        # Ensure merged F..G (cols 6+7) comfortably fits l2 without clipping
        if l2:
            needed_l2 = _max_line_visual_len(l2) + 5.0
            if (col_widths[6] + col_widths[7]) < needed_l2:
                extra = (needed_l2 - (col_widths[6] + col_widths[7])) / 2.0
                col_widths[6] += extra
                col_widths[7] += extra

    # Write Metadata Block (Rows 3+) with merged label/value spans and dynamic row heights
    lbl1_width = col_widths[1] + col_widths[2]
    val1_short_width = col_widths[3] + col_widths[4] + col_widths[5]
    lbl2_width = col_widths[6] + col_widths[7]
    val2_width = col_widths[8]
    val1_full_width = sum(col_widths[c] for c in range(3, 9))

    for offset, (l1, v1, l2, v2) in enumerate(meta_pairs, start=3):
        ws.merge_cells(start_row=offset, start_column=1, end_row=offset, end_column=2)
        c_l1 = ws.cell(row=offset, column=1, value=l1)
        c_l1.font = meta_lbl_font
        c_l1.fill = meta_lbl_fill
        c_l1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, readingOrder=1)
        for c_i in (1, 2):
            ws.cell(row=offset, column=c_i).border = cell_border
            ws.cell(row=offset, column=c_i).fill = meta_lbl_fill

        if l2:
            ws.merge_cells(start_row=offset, start_column=3, end_row=offset, end_column=5)
            c_v1 = ws.cell(row=offset, column=3, value=v1)
            c_v1.font = meta_val_font
            c_v1.fill = meta_val_fill
            _v1_is_ar = _contains_arabic(str(v1 or ""))
            c_v1.alignment = Alignment(
                horizontal="right" if _v1_is_ar else "left",
                vertical="center",
                wrap_text=True,
                readingOrder=2 if _v1_is_ar else 1,
            )
            for c_i in range(3, 6):
                ws.cell(row=offset, column=c_i).border = cell_border
                ws.cell(row=offset, column=c_i).fill = meta_val_fill

            ws.merge_cells(start_row=offset, start_column=6, end_row=offset, end_column=7)
            c_l2 = ws.cell(row=offset, column=6, value=l2)
            c_l2.font = meta_lbl_font
            c_l2.fill = meta_lbl_fill
            c_l2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, readingOrder=1)
            for c_i in (6, 7):
                ws.cell(row=offset, column=c_i).border = cell_border
                ws.cell(row=offset, column=c_i).fill = meta_lbl_fill

            c_v2 = ws.cell(row=offset, column=8, value=v2)
            c_v2.font = meta_val_font
            c_v2.fill = meta_val_fill
            c_v2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
            c_v2.border = cell_border

            row_lines = max(
                _estimate_wrapped_lines(l1, lbl1_width),
                _estimate_wrapped_lines(v1, val1_short_width),
                _estimate_wrapped_lines(l2, lbl2_width),
                _estimate_wrapped_lines(v2, val2_width),
            )
            ws.row_dimensions[offset].height = max(26, row_lines * 18 + 10)
        else:
            # Full-width rows (Location, Work Description, optional Notes): auto-bidi alignment
            ws.merge_cells(start_row=offset, start_column=3, end_row=offset, end_column=8)
            c_v1 = ws.cell(row=offset, column=3, value=v1)
            c_v1.font = meta_val_font
            c_v1.fill = meta_val_fill
            _v1_is_ar = _contains_arabic(str(v1 or ""))
            c_v1.alignment = Alignment(
                horizontal="right" if _v1_is_ar else "left",
                vertical="center",
                wrap_text=True,
                readingOrder=2 if _v1_is_ar else 1,
            )
            for c_i in range(3, 9):
                ws.cell(row=offset, column=c_i).border = cell_border
                ws.cell(row=offset, column=c_i).fill = meta_val_fill

            row_lines = max(
                _estimate_wrapped_lines(l1, lbl1_width),
                _estimate_wrapped_lines(v1, val1_full_width),
            )
            ws.row_dimensions[offset].height = max(26, row_lines * 18 + 12)

    # Write Table Header
    ws.row_dimensions[hdr_row].height = 36
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=hdr_row, column=col_idx, value=text)
        cell.font = hdr_font
        cell.fill = sub_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
        cell.border = hdr_border

    # Write Table Body (dynamic Excel formulas in Column H for live recalculation)
    first_data_row = hdr_row + 1
    cur_row = first_data_row
    for seq_idx, vals in enumerate(parsed_rows, start=1):
        is_even = (seq_idx % 2 == 0)
        max_row_lines = 1
        for col_idx, val in enumerate(vals, start=1):
            cell_val: Any = f"=ROUND(F{cur_row}*G{cur_row},2)" if col_idx == 8 else val
            cell = ws.cell(row=cur_row, column=col_idx, value=cell_val)
            cell.font = body_font
            cell.border = cell_border
            if is_even:
                cell.fill = zebra_fill
            if col_idx == 3:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, readingOrder=1)
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
            if col_idx in (6, 7, 8):
                cell.number_format = "#,##0.00"
                disp_str = f"{float(val):,.2f}"
            else:
                disp_str = str(val)
            max_row_lines = max(max_row_lines, _estimate_wrapped_lines(disp_str, col_widths[col_idx]))

        ws.row_dimensions[cur_row].height = max(24, max_row_lines * 17 + 10)
        cur_row += 1
    last_data_row = cur_row - 1

    # RULE_08: Dynamic Excel formula for Items Count in Metadata (Row 5, Col H)
    cnt_cell = ws.cell(row=5, column=8)
    cnt_cell.value = (
        f"=COUNTA(C{first_data_row}:C{last_data_row})"
        if last_data_row >= first_data_row
        else 0
    )
    cnt_cell.number_format = "#,##0"

    # Grand Total Row (dynamic SUM formula over Column H)
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=7)
    tot_lbl = ws.cell(row=cur_row, column=1, value="الإجمالي العام لقيمة أمر الشغل (Grand Total Cost — EGP)")
    tot_lbl.font = bold_font
    tot_lbl.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
    for c_i in range(1, 8):
        ws.cell(row=cur_row, column=c_i).fill = total_fill
        ws.cell(row=cur_row, column=c_i).border = total_border

    grand_total_val: Any = (
        f"=SUM(H{first_data_row}:H{last_data_row})"
        if last_data_row >= first_data_row
        else 0.0
    )
    tot_val = ws.cell(row=cur_row, column=8, value=grand_total_val)
    tot_val.font = bold_font
    tot_val.fill = total_fill
    tot_val.alignment = Alignment(horizontal="center", vertical="center", readingOrder=1)
    tot_val.number_format = "#,##0.00"
    tot_val.border = total_border
    ws.row_dimensions[cur_row].height = 30

    # Signature Blocks
    sig_row = cur_row + 3
    sigs = [
        (1, 2, "المهندس المدني\n(Civil Engineer)"),
        (3, 5, "نائب مدير عام المشروعات\n(Deputy Projects General Manager)"),
        (6, 8, "مدير عام المشروعات\n(Projects General Manager)"),
    ]
    ws.row_dimensions[sig_row].height = 36
    ws.row_dimensions[sig_row + 1].height = 32
    for c_start, c_end, title in sigs:
        ws.merge_cells(start_row=sig_row, start_column=c_start, end_row=sig_row, end_column=c_end)
        c_hdr = ws.cell(row=sig_row, column=c_start, value=title)
        c_hdr.font = sig_font
        c_hdr.fill = meta_lbl_fill
        c_hdr.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)

        ws.merge_cells(start_row=sig_row + 1, start_column=c_start, end_row=sig_row + 1, end_column=c_end)
        c_box = ws.cell(row=sig_row + 1, column=c_start, value="الاسم / التوقيع: ___________________")
        c_box.font = body_font
        c_box.fill = sig_fill
        c_box.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)

        for r_i in (sig_row, sig_row + 1):
            for c_i in range(c_start, c_end + 1):
                ws.cell(row=r_i, column=c_i).border = cell_border

    # Apply Auto-fitted Column Widths
    for col_idx, final_w in col_widths.items():
        letter = get_column_letter(col_idx)
        ws.column_dimensions[letter].width = round(final_w, 1)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


_PDF_FONT_CACHE: Optional[Tuple[str, str]] = None


def _register_wo_pdf_fonts() -> Tuple[str, str]:
    """
    Register the repository-bundled Unicode TTF font pair (Regular, Bold) with
    full Arabic + Latin + engineering unit glyph coverage (m², m³, kg/cm², etc.)
    via a relative path from this module so Local and Deployed PDFs match 100%.
    """
    global _PDF_FONT_CACHE
    if _PDF_FONT_CACHE is not None:
        return _PDF_FONT_CACHE

    from pathlib import Path
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    fonts_dir = Path(__file__).resolve().parent.parent / "assets" / "fonts"
    reg_name = "WOArabicSans"
    bold_name = "WOArabicSans-Bold"
    reg_path = fonts_dir / "DejaVuSans.ttf"
    bold_path = fonts_dir / "DejaVuSans-Bold.ttf"

    if reg_path.is_file():
        try:
            if reg_name not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont(reg_name, str(reg_path)))
            if bold_path.is_file():
                if bold_name not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(TTFont(bold_name, str(bold_path)))
                pdfmetrics.registerFontFamily(
                    reg_name,
                    normal=reg_name,
                    bold=bold_name,
                    italic=reg_name,
                    boldItalic=bold_name,
                )
                _PDF_FONT_CACHE = (reg_name, bold_name)
            else:
                pdfmetrics.registerFontFamily(
                    reg_name,
                    normal=reg_name,
                    bold=reg_name,
                    italic=reg_name,
                    boldItalic=reg_name,
                )
                _PDF_FONT_CACHE = (reg_name, reg_name)
            return _PDF_FONT_CACHE
        except Exception:
            pass

    _PDF_FONT_CACHE = ("Helvetica", "Helvetica-Bold")
    return _PDF_FONT_CACHE


def _contains_arabic(text: str) -> bool:
    for ch in text:
        code = ord(ch)
        if (
            0x0600 <= code <= 0x06FF
            or 0x0750 <= code <= 0x077F
            or 0x08A0 <= code <= 0x08FF
            or 0xFB50 <= code <= 0xFDFF
            or 0xFE70 <= code <= 0xFEFF
        ):
            return True
    return False


def _format_pdf_text(
    text: str,
    font_name: str,
    font_size: float,
    max_width: float,
) -> str:
    """
    Prepare text for ReportLab Paragraph with proper Arabic ligature shaping,
    bidirectional display ordering, and line-by-line wrapping so multi-line
    Arabic/mixed sentences never invert their line order.
    """
    from xml.sax.saxutils import escape as _xml_escape
    from reportlab.pdfbase import pdfmetrics

    raw = str(text or "")
    if not raw:
        return ""

    if not _contains_arabic(raw):
        return _xml_escape(raw).replace("\n", "<br/>")

    try:
        import arabic_reshaper
        from bidi.algorithm import get_display
    except Exception:
        return _xml_escape(raw).replace("\n", "<br/>")

    safe_width = max(24.0, float(max_width))
    visual_lines: List[str] = []

    for logical_line in raw.splitlines() or [""]:
        stripped = logical_line.strip()
        if not stripped:
            visual_lines.append("")
            continue

        words = stripped.split(" ")
        cur_words: List[str] = []
        for word in words:
            trial = (" ".join(cur_words + [word])) if cur_words else word
            trial_shaped = get_display(arabic_reshaper.reshape(trial))
            if cur_words and pdfmetrics.stringWidth(trial_shaped, font_name, font_size) > safe_width:
                line_shaped = get_display(arabic_reshaper.reshape(" ".join(cur_words)))
                visual_lines.append(_xml_escape(line_shaped))
                cur_words = [word]
            else:
                cur_words.append(word)
        if cur_words:
            line_shaped = get_display(arabic_reshaper.reshape(" ".join(cur_words)))
            visual_lines.append(_xml_escape(line_shaped))

    return "<br/>".join(visual_lines)


def export_wo_to_pdf(
    metadata: Dict[str, Any],
    items_df: pd.DataFrame,
) -> bytes:
    """
    Generate a professionally formatted Landscape A4 PDF Work Order matching
    the structure, metadata, items table, Grand Total, and signature blocks
    of export_wo_to_excel, with full Arabic + English Unicode support.
    """
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (
        KeepTogether,
        Paragraph,
        SimpleDocTemplate,
        Spacer,
        Table,
        TableStyle,
    )

    reg_font, bold_font = _register_wo_pdf_fonts()

    page_w, page_h = landscape(A4)
    margin_x = 12 * mm
    margin_top = 6 * mm
    margin_bottom = 14 * mm
    usable_w = page_w - 2 * margin_x

    navy_bg = colors.HexColor("#0F172A")
    sub_bg = colors.HexColor("#1E3A8A")
    meta_lbl_bg = colors.HexColor("#E2E8F0")
    meta_val_bg = colors.HexColor("#F8FAFC")
    zebra_bg = colors.HexColor("#F1F5F9")
    total_bg = colors.HexColor("#D1FAE5")
    sig_bg = colors.HexColor("#F8FAFC")
    border_clr = colors.HexColor("#94A3B8")
    dark_text = colors.HexColor("#0F172A")
    total_text = colors.HexColor("#065F46")
    sig_text = colors.HexColor("#1E293B")

    def _p(
        text: str,
        *,
        font: str = reg_font,
        size: float = 8.5,
        color: Any = dark_text,
        align: int = TA_LEFT,
        col_w: float = 120.0,
        leading: Optional[float] = None,
    ) -> Paragraph:
        style = ParagraphStyle(
            name="wo_cell",
            fontName=font,
            fontSize=size,
            leading=leading if leading is not None else (size * 1.35),
            textColor=color,
            alignment=align,
            wordWrap="CJK" if _contains_arabic(str(text or "")) else "LTR",
        )
        formatted = _format_pdf_text(str(text or ""), font, size, col_w - 8.0)
        return Paragraph(formatted, style)

    # Column widths across usable_w (8 columns matching Excel)
    # [#, Item Code, Description, Unit, Rate Type, W.O Qty, Unit Price, Total Price]
    col_ratios = [0.04, 0.11, 0.36, 0.07, 0.11, 0.09, 0.10, 0.12]
    col_widths = [usable_w * r for r in col_ratios]

    story: List[Any] = []

    # 1. Title Banner with embedded NORPETCO logo
    title_tbl = _build_pdf_title_banner_with_logo(
        _p,
        title_text="Petromaint Agreement and Work Orders {CSA}",
        usable_w=usable_w,
        bold_font=bold_font,
        font_size=13.0,
        navy_bg=navy_bg,
    )
    story.append(title_tbl)
    story.append(Spacer(1, 3.5 * mm))

    # 2. Metadata Block — Audited against canonical Work Order Data Contract
    audited_meta = _audit_wo_export_metadata(metadata)
    wo_no_str = audited_meta["wo_number"]
    issue_dt_str = audited_meta["issue_date"]
    project_name_str = audited_meta["project_site"]
    dur_str = audited_meta["duration"]
    contractor_str = audited_meta["contractor"]
    location_str = audited_meta["location"]
    type_str = audited_meta["type"]
    items_cnt_str = str(len(items_df))
    wdesc_str = audited_meta["work_description"]
    notes_str = audited_meta["notes"]

    meta_col_w = [usable_w * 0.21, usable_w * 0.36, usable_w * 0.21, usable_w * 0.22]
    full_val_w = meta_col_w[1] + meta_col_w[2] + meta_col_w[3]

    def _val_align(s: str) -> int:
        return TA_RIGHT if _contains_arabic(s) else TA_LEFT

    meta_rows = [
        [
            _p("رقم أمر الشغل (W.O No.):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[0]),
            _p(wo_no_str, font=bold_font, size=8.5, align=_val_align(wo_no_str), col_w=meta_col_w[1]),
            _p("تاريخ الإصدار (Issued Date):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[2]),
            _p(issue_dt_str, font=reg_font, size=8.5, align=TA_CENTER, col_w=meta_col_w[3]),
        ],
        [
            _p("اسم المشروع (Project Name):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[0]),
            _p(project_name_str, font=reg_font, size=8.5, align=_val_align(project_name_str), col_w=meta_col_w[1]),
            _p("مدة التنفيذ (Duration):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[2]),
            _p(dur_str, font=reg_font, size=8.5, align=TA_CENTER, col_w=meta_col_w[3]),
        ],
        [
            _p("المقاول (Contractor):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[0]),
            _p(contractor_str, font=reg_font, size=8.5, align=_val_align(contractor_str), col_w=meta_col_w[1]),
            _p("عدد البنود (Items Count):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[2]),
            _p(items_cnt_str, font=bold_font, size=8.5, align=TA_CENTER, col_w=meta_col_w[3]),
        ],
        [
            _p("Location:", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[0]),
            _p(location_str, font=reg_font, size=8.5, align=_val_align(location_str), col_w=meta_col_w[1]),
            _p("Type:", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[2]),
            _p(type_str, font=reg_font, size=8.5, align=_val_align(type_str), col_w=meta_col_w[3]),
        ],
        [
            _p("وصف الأعمال (Work Description):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[0]),
            _p(wdesc_str, font=reg_font, size=8.5, align=_val_align(wdesc_str), col_w=full_val_w),
            "",
            "",
        ],
    ]
    if notes_str:
        meta_rows.append(
            [
                _p("ملاحظات (Notes):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[0]),
                _p(notes_str, font=reg_font, size=8.5, align=_val_align(notes_str), col_w=full_val_w),
                "",
                "",
            ]
        )

    meta_tbl = Table(meta_rows, colWidths=meta_col_w)
    meta_style_cmds = [
        ("GRID", (0, 0), (-1, -1), 0.6, border_clr),
        ("BACKGROUND", (0, 0), (0, -1), meta_lbl_bg),
        ("BACKGROUND", (2, 0), (2, 3), meta_lbl_bg),
        ("BACKGROUND", (1, 0), (1, -1), meta_val_bg),
        ("BACKGROUND", (3, 0), (3, 3), meta_val_bg),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]
    for _fw_r in range(4, len(meta_rows)):
        meta_style_cmds.append(("SPAN", (1, _fw_r), (3, _fw_r)))
    meta_tbl.setStyle(TableStyle(meta_style_cmds))
    story.append(meta_tbl)
    story.append(Spacer(1, 5 * mm))

    # 3. Items Table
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
    tbl_data: List[List[Any]] = [
        [
            _p(h, font=bold_font, size=8.0, color=colors.white, align=TA_CENTER, col_w=col_widths[i])
            for i, h in enumerate(headers)
        ]
    ]

    grand_total = 0.0
    for seq_idx, (_, r) in enumerate(items_df.iterrows(), start=1):
        qty = round(clean_float(r.get("W.O Qty", 0.0)), 2)
        u_price = round(clean_float(r.get("Unit_Price", 0.0)), 2)
        tot = round(qty * u_price, 2)
        grand_total += tot

        ic_str = _sanitize_excel_text(clean_cell_str(r.get("Item_Code", ""))) or "—"
        desc_str = _sanitize_excel_text(clean_cell_str(r.get("Description", ""))) or "—"
        unit_str = _sanitize_excel_text(clean_cell_str(r.get("Unit", ""))) or "—"
        rt_str = _sanitize_excel_text(clean_cell_str(r.get("Rate_Type", ""))) or "—"

        tbl_data.append(
            [
                _p(str(seq_idx), font=reg_font, size=8.0, align=TA_CENTER, col_w=col_widths[0]),
                _p(ic_str, font=bold_font, size=8.0, align=TA_CENTER, col_w=col_widths[1]),
                _p(desc_str, font=reg_font, size=8.0, align=_val_align(desc_str), col_w=col_widths[2]),
                _p(unit_str, font=reg_font, size=8.0, align=TA_CENTER, col_w=col_widths[3]),
                _p(rt_str, font=reg_font, size=8.0, align=TA_CENTER, col_w=col_widths[4]),
                _p(f"{qty:,.2f}", font=reg_font, size=8.0, align=TA_CENTER, col_w=col_widths[5]),
                _p(f"{u_price:,.2f}", font=reg_font, size=8.0, align=TA_CENTER, col_w=col_widths[6]),
                _p(f"{tot:,.2f}", font=bold_font, size=8.0, align=TA_CENTER, col_w=col_widths[7]),
            ]
        )

    # Grand Total Row
    total_row_idx = len(tbl_data)
    tbl_data.append(
        [
            _p(
                "الإجمالي العام لقيمة أمر الشغل (Grand Total Cost — EGP)",
                font=bold_font,
                size=9.0,
                color=total_text,
                align=TA_CENTER,
                col_w=sum(col_widths[:7]),
            ),
            "",
            "",
            "",
            "",
            "",
            "",
            _p(
                f"{grand_total:,.2f}",
                font=bold_font,
                size=9.5,
                color=total_text,
                align=TA_CENTER,
                col_w=col_widths[7],
            ),
        ]
    )

    items_tbl = Table(tbl_data, colWidths=col_widths, repeatRows=1)
    tbl_style_cmds: List[Any] = [
        ("GRID", (0, 0), (-1, -1), 0.5, border_clr),
        ("BACKGROUND", (0, 0), (-1, 0), sub_bg),
        ("LINEBELOW", (0, 0), (-1, 0), 1.2, sub_bg),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, 0), 6),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
        ("TOPPADDING", (0, 1), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        # Grand Total row styling
        ("SPAN", (0, total_row_idx), (6, total_row_idx)),
        ("BACKGROUND", (0, total_row_idx), (-1, total_row_idx), total_bg),
        ("LINEABOVE", (0, total_row_idx), (-1, total_row_idx), 1.2, sub_bg),
        ("LINEBELOW", (0, total_row_idx), (-1, total_row_idx), 1.5, total_text),
        ("TOPPADDING", (0, total_row_idx), (-1, total_row_idx), 6),
        ("BOTTOMPADDING", (0, total_row_idx), (-1, total_row_idx), 6),
    ]
    for r_idx in range(1, total_row_idx):
        if r_idx % 2 == 0:
            tbl_style_cmds.append(("BACKGROUND", (0, r_idx), (-1, r_idx), zebra_bg))

    items_tbl.setStyle(TableStyle(tbl_style_cmds))
    story.append(items_tbl)
    story.append(Spacer(1, 8 * mm))

    # 4. Signature Blocks (kept together so they don't split across pages)
    sig_col_w = [usable_w / 3.0] * 3
    sig_titles = [
        "المهندس المدني\n(Civil Engineer)",
        "نائب مدير عام المشروعات\n(Deputy Projects General Manager)",
        "مدير عام المشروعات\n(Projects General Manager)",
    ]
    sig_tbl = Table(
        [
            [
                _p(t, font=bold_font, size=8.5, color=sig_text, align=TA_CENTER, col_w=sig_col_w[i])
                for i, t in enumerate(sig_titles)
            ],
            [
                _p(
                    "الاسم / التوقيع: ___________________",
                    font=reg_font,
                    size=8.5,
                    color=dark_text,
                    align=TA_CENTER,
                    col_w=sig_col_w[i],
                )
                for i in range(3)
            ],
        ],
        colWidths=sig_col_w,
        rowHeights=[None, 28],
    )
    sig_tbl.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.6, border_clr),
                ("BACKGROUND", (0, 0), (-1, 0), meta_lbl_bg),
                ("BACKGROUND", (0, 1), (-1, 1), sig_bg),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    story.append(KeepTogether([sig_tbl]))

    def _draw_footer(canvas_obj: Any, doc_obj: Any) -> None:
        canvas_obj.saveState()
        canvas_obj.setFont(reg_font, 7.5)
        canvas_obj.setFillColor(colors.HexColor("#64748B"))
        footer_left = f"Work Order: {wo_no_str}"
        footer_right = f"Page {doc_obj.page}"
        canvas_obj.drawString(margin_x, 7 * mm, footer_left)
        canvas_obj.drawRightString(page_w - margin_x, 7 * mm, footer_right)
        canvas_obj.restoreState()

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=margin_x,
        rightMargin=margin_x,
        topMargin=margin_top,
        bottomMargin=margin_bottom,
        title=f"Work Order - {wo_no_str}",
        author="Petromaint Agreement and Work Orders {CSA}",
    )
    doc.build(story, onFirstPage=_draw_footer, onLaterPages=_draw_footer)
    return buf.getvalue()


def export_detailed_cost_to_excel(
    scope_label: str,
    contractor_label: str,
    wo_groups: List[Dict[str, Any]],
    grand_total: float,
    afe_value: Optional[float] = None,
    afe_title: str = "Project AFE",
    is_all_projects: bool = True,
    location_label: str = "—",
) -> bytes:
    """
    Generate a professionally formatted Excel workbook (.xlsx) for the
    'Detailed Estimated Cost for Projects' report with dynamic formulas,
    per-Work-Order subtotals, Grand Total, and AFE variance comparison.
    """
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Detailed Estimated Cost"
    ws.views.sheetView[0].rightToLeft = False

    # Palette & Styles (matching Petromaint Work Order exports)
    navy_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    sub_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    meta_lbl_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    meta_val_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    zebra_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    wo_sub_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    total_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    surplus_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    over_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    hdr_font = Font(name="Calibri", size=10.5, bold=True, color="FFFFFF")
    meta_lbl_font = Font(name="Calibri", size=10.5, bold=True, color="0F172A")
    meta_val_font = Font(name="Calibri", size=10.5, bold=False, color="0F172A")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    wo_sub_font = Font(name="Calibri", size=10.5, bold=True, color="92400E")
    bold_green_font = Font(name="Calibri", size=11, bold=True, color="065F46")
    bold_red_font = Font(name="Calibri", size=11, bold=True, color="991B1B")

    thin = Side(border_style="thin", color="94A3B8")
    med = Side(border_style="medium", color="1E3A8A")
    dbl = Side(border_style="double", color="065F46")

    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=thin, right=thin, top=med, bottom=med)
    sub_border = Border(left=thin, right=thin, top=med, bottom=thin)
    total_border = Border(left=thin, right=thin, top=med, bottom=dbl)

    # Row 1: Title Banner with embedded NORPETCO logo (12 columns: A..L)
    _apply_excel_title_banner_with_logo(
        ws,
        title_text="Petromaint Agreement — Detailed Estimated Cost for Projects",
        total_cols=12,
        title_font=title_font,
        navy_fill=navy_fill,
        row_height=46.0,
        logo_cols=2,
    )

    scope_clean = _sanitize_excel_text(scope_label) or "All Projects"
    contractor_clean = _sanitize_excel_text(contractor_label) or "—"
    location_clean = _sanitize_excel_text(location_label) or "—"
    total_items_cnt = sum(len(g.get("items") or []) for g in (wo_groups or []))

    # Metadata Block (Rows 3..6)
    meta_rows_spec = [
        ("اسم المشروع (Project Name):", scope_clean, "عدد أوامر الشغل (Work Orders):", len(wo_groups or [])),
        ("المقاول (Contractor):", contractor_clean, "عدد البنود (Items Count):", total_items_cnt),
        (
            f"{_sanitize_excel_text(afe_title) or 'Project AFE'} (ميزانية المشروع):",
            float(afe_value) if afe_value is not None else "غير محدد",
            "التكلفة الإجمالية (Total Cost):",
            round(float(grand_total or 0.0), 2),
        ),
    ]

    afe_cell_coord: Optional[str] = None
    meta_total_cell_coord: Optional[str] = None

    for r_idx, (l1, v1, l2, v2) in enumerate(meta_rows_spec, start=3):
        ws.merge_cells(start_row=r_idx, start_column=1, end_row=r_idx, end_column=2)
        c_l1 = ws.cell(row=r_idx, column=1, value=l1)
        c_l1.font = meta_lbl_font
        c_l1.fill = meta_lbl_fill
        c_l1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, readingOrder=1)
        for ci in (1, 2):
            ws.cell(row=r_idx, column=ci).border = cell_border
            ws.cell(row=r_idx, column=ci).fill = meta_lbl_fill

        ws.merge_cells(start_row=r_idx, start_column=3, end_row=r_idx, end_column=9)
        c_v1 = ws.cell(row=r_idx, column=3, value=v1)
        c_v1.font = meta_val_font
        c_v1.fill = meta_val_fill
        if isinstance(v1, (int, float)):
            c_v1.number_format = "#,##0.00"
            c_v1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
            if r_idx == 5:
                afe_cell_coord = f"C{r_idx}"
        else:
            _v1_ar = _contains_arabic(str(v1 or ""))
            c_v1.alignment = Alignment(
                horizontal="right" if _v1_ar else "left",
                vertical="center",
                wrap_text=True,
                readingOrder=2 if _v1_ar else 1,
            )
        for ci in range(3, 10):
            ws.cell(row=r_idx, column=ci).border = cell_border
            ws.cell(row=r_idx, column=ci).fill = meta_val_fill

        ws.merge_cells(start_row=r_idx, start_column=10, end_row=r_idx, end_column=11)
        c_l2 = ws.cell(row=r_idx, column=10, value=l2)
        c_l2.font = meta_lbl_font
        c_l2.fill = meta_lbl_fill
        c_l2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, readingOrder=1)
        for ci in (10, 11):
            ws.cell(row=r_idx, column=ci).border = cell_border
            ws.cell(row=r_idx, column=ci).fill = meta_lbl_fill

        c_v2 = ws.cell(row=r_idx, column=12, value=v2)
        c_v2.font = bold_green_font if r_idx == 5 else meta_val_font
        c_v2.fill = total_fill if r_idx == 5 else meta_val_fill
        if r_idx == 5:
            c_v2.number_format = "#,##0.00"
            meta_total_cell_coord = f"L{r_idx}"
        elif isinstance(v2, int):
            c_v2.number_format = "#,##0"
        c_v2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
        c_v2.border = cell_border
        ws.row_dimensions[r_idx].height = 26

    # Row 6: Dedicated segregated Location row (full-width value)
    loc_row = 6
    ws.merge_cells(start_row=loc_row, start_column=1, end_row=loc_row, end_column=2)
    c_loc_l = ws.cell(row=loc_row, column=1, value="الموقع (Location):")
    c_loc_l.font = meta_lbl_font
    c_loc_l.fill = meta_lbl_fill
    c_loc_l.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, readingOrder=1)
    for ci in (1, 2):
        ws.cell(row=loc_row, column=ci).border = cell_border
        ws.cell(row=loc_row, column=ci).fill = meta_lbl_fill

    ws.merge_cells(start_row=loc_row, start_column=3, end_row=loc_row, end_column=12)
    c_loc_v = ws.cell(row=loc_row, column=3, value=location_clean)
    c_loc_v.font = meta_val_font
    c_loc_v.fill = meta_val_fill
    _loc_is_ar = _contains_arabic(location_clean)
    c_loc_v.alignment = Alignment(
        horizontal="right" if _loc_is_ar else "left",
        vertical="center",
        wrap_text=True,
        readingOrder=2 if _loc_is_ar else 1,
    )
    for ci in range(3, 13):
        ws.cell(row=loc_row, column=ci).border = cell_border
        ws.cell(row=loc_row, column=ci).fill = meta_val_fill
    ws.row_dimensions[loc_row].height = 26

    # Table Header (Row 8 — 12 columns: Work Order Number | Issued Date | Location | Type | Duration | ...)
    hdr_row = 8
    headers = [
        "Work Order Number",
        "Issued Date",
        "Location",
        "Type",
        "Duration",
        "Item",
        "Description",
        "Unit",
        "Rate Type",
        "Qty",
        "Unit Price (EGP)",
        "Estimated Cost (EGP)",
    ]
    col_widths: Dict[int, float] = {
        1: 18.0,
        2: 13.0,
        3: 20.0,
        4: 14.0,
        5: 11.0,
        6: 13.0,
        7: 36.0,
        8: 10.0,
        9: 15.0,
        10: 12.0,
        11: 16.0,
        12: 19.0,
    }

    ws.row_dimensions[hdr_row].height = 30
    for c_i, h_txt in enumerate(headers, start=1):
        hc = ws.cell(row=hdr_row, column=c_i, value=h_txt)
        hc.font = hdr_font
        hc.fill = sub_fill
        hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
        hc.border = hdr_border

    def _est_lines(txt: str, col_w: float) -> int:
        eff_w = max(8.0, float(col_w) - 3.0)
        total = 0
        for ln in str(txt or "").split("\n"):
            total += max(1, int((len(ln) + eff_w - 1) // eff_w))
        return max(1, total)

    cur_row = hdr_row + 1
    subtotal_rows: List[int] = []
    item_ranges: List[Tuple[int, int]] = []
    seq_counter = 0

    for grp in (wo_groups or []):
        wo_no = _sanitize_excel_text(grp.get("wo_number", "")) or "—"
        wo_proj = _sanitize_excel_text(grp.get("project_site", "")) or "—"
        wo_dt_raw = _sanitize_excel_text(grp.get("issue_date", ""))
        wo_dt = wo_dt_raw[:10] if len(wo_dt_raw) >= 10 and wo_dt_raw[4:5] == "-" else (wo_dt_raw or "—")
        wo_loc = _sanitize_excel_text(grp.get("location", "")) or "—"
        _wo_type_raw = _sanitize_excel_text(grp.get("type") or grp.get("classification") or "")
        wo_type = "—" if (not _wo_type_raw or _wo_type_raw == "لم يتم اختيار نوع") else _wo_type_raw
        wo_dur = _sanitize_excel_text(grp.get("duration", "")) or "—"
        grp_items = grp.get("items") or []
        if not grp_items:
            continue

        grp_start_row = cur_row
        for it in grp_items:
            seq_counter += 1
            is_even = (seq_counter % 2 == 0)
            item_txt = _sanitize_excel_text(it.get("Item", "")) or "—"
            desc_txt = _sanitize_excel_text(it.get("Description", "")) or "—"
            unit_txt = _sanitize_excel_text(it.get("Unit", "")) or "—"
            rt_txt = _sanitize_excel_text(it.get("Rate Type", "")) or "—"
            qty_v = round(clean_float(it.get("Qty", 0.0)), 2)
            up_v = round(clean_float(it.get("Unit Price", 0.0)), 2)

            row_vals: List[Any] = [
                wo_no,
                wo_dt,
                wo_loc,
                wo_type,
                wo_dur,
                item_txt,
                desc_txt,
                unit_txt,
                rt_txt,
                qty_v,
                up_v,
                f"=ROUND(J{cur_row}*K{cur_row},2)",
            ]
            max_lines = 1
            for c_i, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=cur_row, column=c_i, value=val)
                cell.font = body_font
                cell.border = cell_border
                if is_even:
                    cell.fill = zebra_fill
                if c_i == 3:
                    _l_ar = _contains_arabic(wo_loc)
                    cell.alignment = Alignment(
                        horizontal="right" if _l_ar else "left",
                        vertical="center",
                        wrap_text=True,
                        readingOrder=2 if _l_ar else 1,
                    )
                    max_lines = max(max_lines, _est_lines(wo_loc, col_widths[3]))
                elif c_i == 7:
                    _d_ar = _contains_arabic(desc_txt)
                    cell.alignment = Alignment(
                        horizontal="right" if _d_ar else "left",
                        vertical="center",
                        wrap_text=True,
                        readingOrder=2 if _d_ar else 1,
                    )
                    max_lines = max(max_lines, _est_lines(desc_txt, col_widths[7]))
                elif c_i in (10, 11, 12):
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=1)
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
                    max_lines = max(max_lines, _est_lines(str(val), col_widths[c_i]))

            ws.row_dimensions[cur_row].height = max(24, max_lines * 16 + 8)
            cur_row += 1

        grp_end_row = cur_row - 1
        item_ranges.append((grp_start_row, grp_end_row))
        # Per-Work-Order Subtotal Row
        sub_lbl = (
            f"Subtotal — {wo_no} ({wo_proj}) — Estimated Cost:"
            if is_all_projects
            else f"Subtotal — {wo_no} — Estimated Cost:"
        )
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=11)
        c_sl = ws.cell(row=cur_row, column=1, value=sub_lbl)
        c_sl.font = wo_sub_font
        c_sl.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=1)
        for ci in range(1, 12):
            ws.cell(row=cur_row, column=ci).fill = wo_sub_fill
            ws.cell(row=cur_row, column=ci).border = sub_border

        c_sv = ws.cell(row=cur_row, column=12, value=f"=SUM(L{grp_start_row}:L{grp_end_row})")
        c_sv.font = wo_sub_font
        c_sv.fill = wo_sub_fill
        c_sv.number_format = "#,##0.00"
        c_sv.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=1)
        c_sv.border = sub_border
        ws.row_dimensions[cur_row].height = 24
        subtotal_rows.append(cur_row)
        cur_row += 1

    # Grand Total Row
    grand_row = cur_row
    wo_cnt = len(subtotal_rows)
    grand_lbl = f"Total Cost ({scope_clean} — {wo_cnt} Work Order{'s' if wo_cnt != 1 else ''}):"
    ws.merge_cells(start_row=grand_row, start_column=1, end_row=grand_row, end_column=11)
    c_gl = ws.cell(row=grand_row, column=1, value=grand_lbl)
    c_gl.font = bold_green_font
    c_gl.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=1)
    for ci in range(1, 12):
        ws.cell(row=grand_row, column=ci).fill = total_fill
        ws.cell(row=grand_row, column=ci).border = total_border

    grand_formula = (
        "=" + "+".join(f"L{r}" for r in subtotal_rows)
        if subtotal_rows
        else 0.0
    )
    c_gv = ws.cell(row=grand_row, column=12, value=grand_formula)
    c_gv.font = bold_green_font
    c_gv.fill = total_fill
    c_gv.number_format = "#,##0.00"
    c_gv.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=1)
    c_gv.border = total_border
    ws.row_dimensions[grand_row].height = 28

    # Link metadata Total Cost & Items Count cells dynamically (RULE_08)
    if meta_total_cell_coord:
        ws[meta_total_cell_coord] = f"=L{grand_row}"
    if item_ranges:
        cnt_expr = "+".join(f"COUNTA(G{s}:G{e})" for s, e in item_ranges)
        ws["L4"] = f"={cnt_expr}"
        ws["L4"].number_format = "#,##0"

    # AFE Variance Row (below Grand Total)
    diff_row = grand_row + 2
    ws.merge_cells(start_row=diff_row, start_column=1, end_row=diff_row, end_column=11)
    if afe_value is not None and afe_cell_coord:
        is_surplus = (float(afe_value) - float(grand_total or 0.0)) >= 0.0
        diff_lbl = (
            "Remaining Balance (المتبقي من الـ AFE) — [AFE − Total Cost]:"
            if is_surplus
            else "Over Budget (تجاوز الـ AFE) — [AFE − Total Cost]:"
        )
        d_fill = surplus_fill if is_surplus else over_fill
        d_font = bold_green_font if is_surplus else bold_red_font
        c_dl = ws.cell(row=diff_row, column=1, value=diff_lbl)
        c_dl.font = d_font
        c_dl.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=1)
        for ci in range(1, 12):
            ws.cell(row=diff_row, column=ci).fill = d_fill
            ws.cell(row=diff_row, column=ci).border = total_border

        c_dv = ws.cell(row=diff_row, column=12, value=f"=ROUND({afe_cell_coord}-L{grand_row},2)")
        c_dv.font = d_font
        c_dv.fill = d_fill
        c_dv.number_format = "#,##0.00"
        c_dv.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=1)
        c_dv.border = total_border
    else:
        c_dl = ws.cell(row=diff_row, column=1, value="AFE − Total Cost (الفرق بين الميزانية والتكلفة الإجمالية):")
        c_dl.font = meta_lbl_font
        c_dl.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=1)
        for ci in range(1, 12):
            ws.cell(row=diff_row, column=ci).fill = meta_lbl_fill
            ws.cell(row=diff_row, column=ci).border = cell_border
        c_dv = ws.cell(row=diff_row, column=12, value="AFE غير محدد")
        c_dv.font = meta_val_font
        c_dv.fill = meta_val_fill
        c_dv.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=2)
        c_dv.border = cell_border
    ws.row_dimensions[diff_row].height = 26

    for c_i, w_val in col_widths.items():
        ws.column_dimensions[get_column_letter(c_i)].width = w_val

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def export_detailed_cost_to_pdf(
    scope_label: str,
    contractor_label: str,
    wo_groups: List[Dict[str, Any]],
    grand_total: float,
    afe_value: Optional[float] = None,
    afe_title: str = "Project AFE",
    is_all_projects: bool = True,
    location_label: str = "—",
) -> bytes:
    """
    Generate a professionally formatted Landscape A4 PDF report for
    'Detailed Estimated Cost for Projects' using bundled Unicode TTF fonts
    (DejaVuSans) with proper Arabic shaping/BiDi and untouched English numerals/units.
    """
    from xml.sax.saxutils import escape as xml_escape
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    reg_font, bold_font = _register_wo_pdf_fonts()

    page_w, _page_h = landscape(A4)
    margin_x = 12 * mm
    margin_top = 6 * mm
    margin_bottom = 14 * mm
    usable_w = page_w - 2 * margin_x

    navy_bg = colors.HexColor("#0F172A")
    sub_bg = colors.HexColor("#1E3A8A")
    meta_lbl_bg = colors.HexColor("#E2E8F0")
    meta_val_bg = colors.HexColor("#F8FAFC")
    zebra_bg = colors.HexColor("#F1F5F9")
    wo_sub_bg = colors.HexColor("#FEF3C7")
    total_bg = colors.HexColor("#D1FAE5")
    surplus_bg = colors.HexColor("#DCFCE7")
    over_bg = colors.HexColor("#FEE2E2")
    border_clr = colors.HexColor("#94A3B8")
    dark_text = colors.HexColor("#0F172A")
    wo_sub_text = colors.HexColor("#92400E")
    total_text = colors.HexColor("#065F46")
    over_text = colors.HexColor("#991B1B")

    def _p(
        text: Any,
        *,
        font: str = reg_font,
        size: float = 8.0,
        color: Any = dark_text,
        align: int = TA_LEFT,
        leading: Optional[float] = None,
        col_w: Optional[float] = None,
    ) -> Paragraph:
        formatted = _format_pdf_text(text, font_name=font, font_size=size, max_width=col_w)
        safe = xml_escape(formatted).replace("\n", "<br/>")
        st_obj = ParagraphStyle(
            name="dc_pdf_cell",
            fontName=font,
            fontSize=size,
            leading=leading if leading is not None else round(size * 1.32, 2),
            textColor=color,
            alignment=align,
            wordWrap="CJK" if _contains_arabic(str(text or "")) else "LTR",
        )
        return Paragraph(safe, st_obj)

    def _val_align(s: str) -> int:
        return TA_RIGHT if _contains_arabic(s) else TA_LEFT

    scope_clean = _sanitize_excel_text(scope_label) or "All Projects"
    contractor_clean = _sanitize_excel_text(contractor_label) or "—"
    location_clean = _sanitize_excel_text(location_label) or "—"
    total_items_cnt = sum(len(g.get("items") or []) for g in (wo_groups or []))
    afe_disp = f"{float(afe_value):,.2f} EGP" if afe_value is not None else "غير محدد"
    total_disp = f"{round(float(grand_total or 0.0), 2):,.2f} EGP"

    story: List[Any] = []

    # 1. Title Banner with embedded NORPETCO logo
    title_tbl = _build_pdf_title_banner_with_logo(
        _p,
        title_text="Petromaint Agreement — Detailed Estimated Cost for Projects",
        usable_w=usable_w,
        bold_font=bold_font,
        font_size=13.0,
        navy_bg=navy_bg,
    )
    story.append(title_tbl)
    story.append(Spacer(1, 4 * mm))

    # 2. Metadata Summary Table
    meta_col_w = [usable_w * 0.22, usable_w * 0.34, usable_w * 0.22, usable_w * 0.22]
    meta_full_val_w = meta_col_w[1] + meta_col_w[2] + meta_col_w[3]
    meta_rows = [
        [
            _p("اسم المشروع (Project Name):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[0]),
            _p(scope_clean, font=bold_font, size=8.5, align=_val_align(scope_clean), col_w=meta_col_w[1]),
            _p("عدد أوامر الشغل (Work Orders):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[2]),
            _p(str(len(wo_groups or [])), font=bold_font, size=8.5, align=TA_CENTER, col_w=meta_col_w[3]),
        ],
        [
            _p("المقاول (Contractor):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[0]),
            _p(contractor_clean, font=reg_font, size=8.5, align=_val_align(contractor_clean), col_w=meta_col_w[1]),
            _p("عدد البنود (Items Count):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[2]),
            _p(str(total_items_cnt), font=bold_font, size=8.5, align=TA_CENTER, col_w=meta_col_w[3]),
        ],
        [
            _p(f"{_sanitize_excel_text(afe_title) or 'Project AFE'}:", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[0]),
            _p(afe_disp, font=bold_font, size=8.5, align=_val_align(afe_disp), col_w=meta_col_w[1]),
            _p("التكلفة الإجمالية (Total Cost):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[2]),
            _p(total_disp, font=bold_font, size=8.5, color=total_text, align=TA_CENTER, col_w=meta_col_w[3]),
        ],
        [
            _p("الموقع (Location):", font=bold_font, size=8.5, align=TA_LEFT, col_w=meta_col_w[0]),
            _p(location_clean, font=reg_font, size=8.5, align=_val_align(location_clean), col_w=meta_full_val_w),
            "",
            "",
        ],
    ]
    meta_tbl = Table(meta_rows, colWidths=meta_col_w)
    meta_tbl.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.6, border_clr),
                ("BACKGROUND", (0, 0), (0, -1), meta_lbl_bg),
                ("BACKGROUND", (2, 0), (2, 2), meta_lbl_bg),
                ("BACKGROUND", (1, 0), (1, -1), meta_val_bg),
                ("BACKGROUND", (3, 0), (3, 1), meta_val_bg),
                ("BACKGROUND", (3, 2), (3, 2), total_bg),
                ("SPAN", (1, 3), (3, 3)),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    story.append(meta_tbl)
    story.append(Spacer(1, 4 * mm))

    # 3. Detailed Estimated Cost Items Table (12 columns: Work Order Number | Issued Date | Location | Type | Duration | ...)
    col_widths = [
        usable_w * 0.095,  # Work Order Number
        usable_w * 0.075,  # Issued Date
        usable_w * 0.100,  # Location
        usable_w * 0.065,  # Type
        usable_w * 0.055,  # Duration
        usable_w * 0.065,  # Item
        usable_w * 0.185,  # Description
        usable_w * 0.045,  # Unit
        usable_w * 0.075,  # Rate Type
        usable_w * 0.060,  # Qty
        usable_w * 0.085,  # Unit Price (EGP)
        usable_w * 0.095,  # Estimated Cost (EGP)
    ]
    headers = [
        "Work Order\nNumber",
        "Issued Date",
        "Location",
        "Type",
        "Duration",
        "Item",
        "Description",
        "Unit",
        "Rate Type",
        "Qty",
        "Unit Price\n(EGP)",
        "Estimated Cost\n(EGP)",
    ]
    tbl_data: List[List[Any]] = [
        [
            _p(h, font=bold_font, size=7.4, color=colors.white, align=TA_CENTER, col_w=col_widths[i])
            for i, h in enumerate(headers)
        ]
    ]
    tbl_style_cmds: List[Any] = [
        ("GRID", (0, 0), (-1, -1), 0.5, border_clr),
        ("BACKGROUND", (0, 0), (-1, 0), sub_bg),
        ("LINEBELOW", (0, 0), (-1, 0), 1.2, sub_bg),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, 0), 6),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
        ("TOPPADDING", (0, 1), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 3.0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3.0),
    ]

    span_11_w = sum(col_widths[:11])
    item_seq = 0
    for grp in (wo_groups or []):
        wo_no = _sanitize_excel_text(grp.get("wo_number", "")) or "—"
        wo_proj = _sanitize_excel_text(grp.get("project_site", "")) or "—"
        wo_dt_raw = _sanitize_excel_text(grp.get("issue_date", ""))
        wo_dt = wo_dt_raw[:10] if len(wo_dt_raw) >= 10 and wo_dt_raw[4:5] == "-" else (wo_dt_raw or "—")
        wo_loc = _sanitize_excel_text(grp.get("location", "")) or "—"
        _wo_type_raw = _sanitize_excel_text(grp.get("type") or grp.get("classification") or "")
        wo_type = "—" if (not _wo_type_raw or _wo_type_raw == "لم يتم اختيار نوع") else _wo_type_raw
        wo_dur = _sanitize_excel_text(grp.get("duration", "")) or "—"
        grp_items = grp.get("items") or []
        if not grp_items:
            continue

        for it in grp_items:
            item_seq += 1
            r_idx = len(tbl_data)
            item_txt = _sanitize_excel_text(it.get("Item", "")) or "—"
            desc_txt = _sanitize_excel_text(it.get("Description", "")) or "—"
            unit_txt = _sanitize_excel_text(it.get("Unit", "")) or "—"
            rt_txt = _sanitize_excel_text(it.get("Rate Type", "")) or "—"
            qty_v = round(clean_float(it.get("Qty", 0.0)), 2)
            up_v = round(clean_float(it.get("Unit Price", 0.0)), 2)
            tp_v = round(clean_float(it.get("Estimated Cost", round(qty_v * up_v, 2))), 2)

            tbl_data.append(
                [
                    _p(wo_no, font=bold_font, size=7.1, align=TA_CENTER, col_w=col_widths[0]),
                    _p(wo_dt, font=reg_font, size=7.1, align=TA_CENTER, col_w=col_widths[1]),
                    _p(wo_loc, font=reg_font, size=7.1, align=_val_align(wo_loc), col_w=col_widths[2]),
                    _p(wo_type, font=reg_font, size=7.1, align=TA_CENTER, col_w=col_widths[3]),
                    _p(wo_dur, font=reg_font, size=7.1, align=TA_CENTER, col_w=col_widths[4]),
                    _p(item_txt, font=reg_font, size=7.1, align=TA_CENTER, col_w=col_widths[5]),
                    _p(desc_txt, font=reg_font, size=7.1, align=_val_align(desc_txt), col_w=col_widths[6]),
                    _p(unit_txt, font=reg_font, size=7.1, align=TA_CENTER, col_w=col_widths[7]),
                    _p(rt_txt, font=reg_font, size=7.1, align=TA_CENTER, col_w=col_widths[8]),
                    _p(f"{qty_v:,.2f}", font=reg_font, size=7.1, align=TA_RIGHT, col_w=col_widths[9]),
                    _p(f"{up_v:,.2f}", font=reg_font, size=7.1, align=TA_RIGHT, col_w=col_widths[10]),
                    _p(f"{tp_v:,.2f}", font=bold_font, size=7.1, align=TA_RIGHT, col_w=col_widths[11]),
                ]
            )
            if item_seq % 2 == 0:
                tbl_style_cmds.append(("BACKGROUND", (0, r_idx), (-1, r_idx), zebra_bg))

        # Per-Work-Order Subtotal Row
        sub_r_idx = len(tbl_data)
        sub_lbl = (
            f"Subtotal — {wo_no} ({wo_proj}) — Estimated Cost:"
            if is_all_projects
            else f"Subtotal — {wo_no} — Estimated Cost:"
        )
        sub_val = round(clean_float(grp.get("subtotal", 0.0)), 2)
        tbl_data.append(
            [
                _p(sub_lbl, font=bold_font, size=7.8, color=wo_sub_text, align=TA_RIGHT, col_w=span_11_w),
                "", "", "", "", "", "", "", "", "", "",
                _p(f"{sub_val:,.2f} EGP", font=bold_font, size=7.8, color=wo_sub_text, align=TA_RIGHT, col_w=col_widths[11]),
            ]
        )
        tbl_style_cmds.extend(
            [
                ("SPAN", (0, sub_r_idx), (10, sub_r_idx)),
                ("BACKGROUND", (0, sub_r_idx), (-1, sub_r_idx), wo_sub_bg),
                ("LINEABOVE", (0, sub_r_idx), (-1, sub_r_idx), 0.8, wo_sub_text),
            ]
        )

    # Grand Total Row
    gt_r_idx = len(tbl_data)
    wo_cnt = len(wo_groups or [])
    gt_lbl = f"Total Cost ({scope_clean} — {wo_cnt} Work Order{'s' if wo_cnt != 1 else ''}):"
    tbl_data.append(
        [
            _p(gt_lbl, font=bold_font, size=8.2, color=total_text, align=TA_RIGHT, col_w=span_11_w),
            "", "", "", "", "", "", "", "", "", "",
            _p(total_disp, font=bold_font, size=8.2, color=total_text, align=TA_RIGHT, col_w=col_widths[11]),
        ]
    )
    tbl_style_cmds.extend(
        [
            ("SPAN", (0, gt_r_idx), (10, gt_r_idx)),
            ("BACKGROUND", (0, gt_r_idx), (-1, gt_r_idx), total_bg),
            ("LINEABOVE", (0, gt_r_idx), (-1, gt_r_idx), 1.2, sub_bg),
            ("LINEBELOW", (0, gt_r_idx), (-1, gt_r_idx), 1.5, total_text),
            ("TOPPADDING", (0, gt_r_idx), (-1, gt_r_idx), 6),
            ("BOTTOMPADDING", (0, gt_r_idx), (-1, gt_r_idx), 6),
        ]
    )

    cost_tbl = Table(tbl_data, colWidths=col_widths, repeatRows=1)
    cost_tbl.setStyle(TableStyle(tbl_style_cmds))
    story.append(cost_tbl)
    story.append(Spacer(1, 5 * mm))

    # 4. AFE Variance Summary Bar
    if afe_value is not None:
        afe_diff = round(float(afe_value) - float(grand_total or 0.0), 2)
        is_surplus = afe_diff >= 0.0
        d_bg = surplus_bg if is_surplus else over_bg
        d_clr = total_text if is_surplus else over_text
        d_lbl = (
            "Remaining Balance (المتبقي من الـ AFE)"
            if is_surplus
            else "Over Budget (تجاوز الـ AFE)"
        )
        d_sign = "+" if afe_diff > 0 else ("-" if afe_diff < 0 else "")
        d_val_txt = f"{d_sign}{abs(afe_diff):,.2f} EGP"
        d_mid_txt = f"AFE: {float(afe_value):,.2f}  −  Total Cost: {float(grand_total or 0.0):,.2f}"
        diff_col_w = [usable_w * 0.34, usable_w * 0.42, usable_w * 0.24]
        diff_tbl = Table(
            [
                [
                    _p(d_lbl, font=bold_font, size=8.5, color=d_clr, align=TA_LEFT, col_w=diff_col_w[0]),
                    _p(d_mid_txt, font=bold_font, size=8.5, color=dark_text, align=TA_CENTER, col_w=diff_col_w[1]),
                    _p(d_val_txt, font=bold_font, size=9.0, color=d_clr, align=TA_RIGHT, col_w=diff_col_w[2]),
                ]
            ],
            colWidths=diff_col_w,
        )
        diff_tbl.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.8, d_clr),
                    ("BACKGROUND", (0, 0), (-1, -1), d_bg),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ]
            )
        )
        story.append(diff_tbl)

    def _draw_footer(canvas_obj: Any, doc_obj: Any) -> None:
        canvas_obj.saveState()
        canvas_obj.setFont(reg_font, 7.5)
        canvas_obj.setFillColor(colors.HexColor("#64748B"))
        canvas_obj.drawString(margin_x, 7 * mm, f"Detailed Estimated Cost — {scope_clean}")
        canvas_obj.drawRightString(page_w - margin_x, 7 * mm, f"Page {doc_obj.page}")
        canvas_obj.restoreState()

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=margin_x,
        rightMargin=margin_x,
        topMargin=margin_top,
        bottomMargin=margin_bottom,
        title=f"Detailed Estimated Cost - {scope_clean}",
        author="Petromaint Agreement and Work Orders {CSA}",
    )
    doc.build(story, onFirstPage=_draw_footer, onLaterPages=_draw_footer)
    buf.seek(0)
    return buf.getvalue()



def export_filtered_wos_to_excel(
    records: List[Dict[str, Any]],
    period_label: str,
    sort_label: str = "Issue Date (Descending)",
) -> bytes:
    """
    Export filtered Work Orders (from Work Orders Sort & Filter) to a formatted
    Excel (.xlsx) workbook with Period Scope header and 100% RULE_08 dynamic formulas.
    """
    import math
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Filtered Work Orders"
    ws.views.sheetView[0].rightToLeft = False
    ws.views.sheetView[0].showGridLines = True

    font_name = "Calibri"
    title_font = Font(name=font_name, size=14, bold=True, color="FFFFFF")
    meta_lbl_font = Font(name=font_name, size=10, bold=True, color="0F172A")
    meta_val_font = Font(name=font_name, size=10, bold=False, color="1E293B")
    hdr_font = Font(name=font_name, size=10, bold=True, color="FFFFFF")
    body_font = Font(name=font_name, size=10, bold=False, color="111827")
    bold_font = Font(name=font_name, size=10.5, bold=True, color="0F172A")

    navy_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    sub_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    meta_lbl_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    meta_val_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    zebra_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    total_fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")

    thin = Side(border_style="thin", color="CBD5E1")
    med_dark = Side(border_style="medium", color="0F172A")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=thin, right=thin, top=med_dark, bottom=med_dark)
    total_border = Border(left=thin, right=thin, top=med_dark, bottom=med_dark)

    total_cols = 11
    # Row 1: Title Banner with embedded NORPETCO logo
    _apply_excel_title_banner_with_logo(
        ws,
        title_text="Petromaint Agreement and Work Orders {CSA} — Filtered Work Orders Report",
        total_cols=total_cols,
        title_font=title_font,
        navy_fill=navy_fill,
        row_height=46.0,
        logo_cols=2,
    )

    period_clean = _sanitize_excel_text(clean_cell_str(period_label) or "All Periods")
    sort_clean = _sanitize_excel_text(clean_cell_str(sort_label) or "Issue Date")
    gen_date = datetime.date.today().strftime("%Y-%m-%d")

    # Metadata Block (Rows 3-5)
    meta_rows = [
        (3, "نطاق الفترة (Period Scope):", period_clean, "تاريخ التصدير (Export Date):", gen_date),
        (4, "الفرز المعتمد (Sort Order):", sort_clean, "عدد أوامر الشغل (Work Orders):", 0),
        (5, "المصدر (Source):", "Work Orders Manager — Sort & Filter", "الإجمالي العام (Total Value — EGP):", 0.0),
    ]
    for r_idx, l1, v1, l2, v2 in meta_rows:
        ws.merge_cells(start_row=r_idx, start_column=1, end_row=r_idx, end_column=2)
        ws.merge_cells(start_row=r_idx, start_column=3, end_row=r_idx, end_column=6)
        ws.merge_cells(start_row=r_idx, start_column=7, end_row=r_idx, end_column=8)
        ws.merge_cells(start_row=r_idx, start_column=9, end_row=r_idx, end_column=11)

        c_l1 = ws.cell(row=r_idx, column=1, value=l1)
        c_l1.font = meta_lbl_font
        c_l1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, readingOrder=1)
        c_v1 = ws.cell(row=r_idx, column=3, value=v1)
        c_v1.font = meta_val_font
        _ar1 = _contains_arabic(str(v1))
        c_v1.alignment = Alignment(
            horizontal="right" if _ar1 else "left",
            vertical="center",
            wrap_text=True,
            readingOrder=2 if _ar1 else 1,
        )
        c_l2 = ws.cell(row=r_idx, column=7, value=l2)
        c_l2.font = meta_lbl_font
        c_l2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, readingOrder=1)
        c_v2 = ws.cell(row=r_idx, column=9, value=v2)
        c_v2.font = bold_font if r_idx == 5 else meta_val_font
        c_v2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
        if r_idx == 4:
            c_v2.number_format = "#,##0"
        elif r_idx == 5:
            c_v2.number_format = "#,##0.00"

        for ci in range(1, total_cols + 1):
            cc = ws.cell(row=r_idx, column=ci)
            cc.border = cell_border
            cc.fill = meta_lbl_fill if ci in (1, 2, 7, 8) else meta_val_fill
        ws.row_dimensions[r_idx].height = 24

    # Table Header (Row 7 — 11 columns including Location, Type, Duration)
    hdr_row = 7
    headers = [
        "#",
        "Work Order Number",
        "Issued Date",
        "Year",
        "Month",
        "Project Name",
        "Location",
        "Type",
        "Duration",
        "Total Value (EGP)",
        "Work Description",
    ]
    for ci, h_txt in enumerate(headers, start=1):
        hc = ws.cell(row=hdr_row, column=ci, value=h_txt)
        hc.font = hdr_font
        hc.fill = sub_fill
        hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
        hc.border = hdr_border
    ws.row_dimensions[hdr_row].height = 28

    col_widths = {1: 6.0, 2: 20.0, 3: 14.0, 4: 9.0, 5: 13.0, 6: 24.0, 7: 20.0, 8: 14.0, 9: 11.0, 10: 19.0, 11: 42.0}
    month_names = {
        1: "01 - Jan", 2: "02 - Feb", 3: "03 - Mar", 4: "04 - Apr",
        5: "05 - May", 6: "06 - Jun", 7: "07 - Jul", 8: "08 - Aug",
        9: "09 - Sep", 10: "10 - Oct", 11: "11 - Nov", 12: "12 - Dec",
    }

    first_data_row = hdr_row + 1
    cur_row = first_data_row
    for idx, rec in enumerate(records or [], start=1):
        wo_no = _sanitize_excel_text(clean_cell_str(rec.get("wo_number") or "—"))
        iss_dt = _sanitize_excel_text(clean_cell_str(rec.get("issue_date") or "—"))
        yr_val: Any = "—"
        mo_val = "—"
        try:
            parts = iss_dt[:10].split("-")
            if len(parts) >= 2 and parts[0].isdigit() and parts[1].isdigit():
                yr_val = int(parts[0])
                mo_val = month_names.get(int(parts[1]), parts[1])
        except Exception:
            pass
        proj = _sanitize_excel_text(clean_cell_str(rec.get("project_site") or "—"))
        loc = _sanitize_excel_text(clean_cell_str(rec.get("location") or "—"))
        _wt_raw = _sanitize_excel_text(clean_cell_str(rec.get("type") or rec.get("classification") or ""))
        wtype = "—" if (not _wt_raw or _wt_raw == "لم يتم اختيار نوع") else _wt_raw
        wdur = _sanitize_excel_text(clean_cell_str(rec.get("duration") or "—"))
        gt_val = round(clean_float(rec.get("grand_total", 0.0)), 2)
        wdesc = _sanitize_excel_text(clean_cell_str(rec.get("work_description") or "—"))

        row_vals = [idx, wo_no, iss_dt, yr_val, mo_val, proj, loc, wtype, wdur, gt_val, wdesc]
        is_even = (idx % 2 == 0)
        max_lines = 1
        for ci, val in enumerate(row_vals, start=1):
            c = ws.cell(row=cur_row, column=ci, value=val)
            c.font = body_font
            c.border = cell_border
            if is_even:
                c.fill = zebra_fill
            if ci == 10:
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=1)
            elif ci in (6, 7, 11):
                _is_ar = _contains_arabic(str(val))
                c.alignment = Alignment(
                    horizontal="right" if _is_ar else "left",
                    vertical="center",
                    wrap_text=True,
                    readingOrder=2 if _is_ar else 1,
                )
            else:
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
            s_len = len(str(val))
            eff_w = max(8.0, col_widths[ci] - 2.0)
            max_lines = max(max_lines, max(1, int(math.ceil(s_len / eff_w))))

        ws.row_dimensions[cur_row].height = max(22, min(96, max_lines * 16 + 8))
        cur_row += 1

    last_data_row = cur_row - 1
    grand_row = cur_row

    # Grand Total Row (RULE_08 dynamic SUM formula)
    ws.merge_cells(start_row=grand_row, start_column=1, end_row=grand_row, end_column=9)
    gt_lbl = ws.cell(row=grand_row, column=1, value="الإجمالي العام للأوامر المفلترة (Grand Total — EGP)")
    gt_lbl.font = bold_font
    gt_lbl.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=1)
    for ci in range(1, total_cols + 1):
        cc = ws.cell(row=grand_row, column=ci)
        cc.fill = total_fill
        cc.border = total_border

    gt_cell = ws.cell(
        row=grand_row,
        column=10,
        value=f"=SUM(J{first_data_row}:J{last_data_row})" if last_data_row >= first_data_row else 0.0,
    )
    gt_cell.font = bold_font
    gt_cell.number_format = "#,##0.00"
    gt_cell.alignment = Alignment(horizontal="right", vertical="center", readingOrder=1)
    ws.row_dimensions[grand_row].height = 28

    # RULE_08 dynamic metadata formulas (Count & Total Value linked directly to table)
    ws.cell(
        row=4,
        column=9,
        value=f"=COUNTA(B{first_data_row}:B{last_data_row})" if last_data_row >= first_data_row else 0,
    )
    ws.cell(row=5, column=9, value=f"=J{grand_row}")

    for ci, w in col_widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws.freeze_panes = f"A{first_data_row}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def export_filtered_wos_to_pdf(
    records: List[Dict[str, Any]],
    period_label: str,
    sort_label: str = "Issue Date (Descending)",
) -> bytes:
    """
    Export filtered Work Orders (from Work Orders Sort & Filter) to a clean
    Landscape A4 PDF report with Period Scope in the header.
    """
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    reg_font, bold_font = _register_wo_pdf_fonts()
    page_w, _ = landscape(A4)
    margin_x = 12 * mm
    margin_top = 6 * mm
    margin_bottom = 14 * mm
    usable_w = page_w - 2 * margin_x

    navy_bg = colors.HexColor("#0F172A")
    sub_bg = colors.HexColor("#1E3A8A")
    meta_lbl_bg = colors.HexColor("#E2E8F0")
    meta_val_bg = colors.HexColor("#F8FAFC")
    zebra_bg = colors.HexColor("#F1F5F9")
    total_bg = colors.HexColor("#DBEAFE")
    grid_clr = colors.HexColor("#CBD5E1")
    dark_text = colors.HexColor("#0F172A")

    def _p(txt: Any, font: str = reg_font, size: float = 8.2, color: Any = dark_text, align: int = TA_LEFT, col_w: float = 80.0) -> Paragraph:
        s = _format_pdf_text(str(txt or ""), font_name=font, font_size=size, max_width=max(20.0, col_w - 8.0))
        style = ParagraphStyle(
            name=f"sf_p_{id(txt)}_{size}",
            fontName=font,
            fontSize=size,
            leading=size * 1.32,
            textColor=color,
            alignment=align,
        )
        return Paragraph(s, style)

    period_clean = clean_cell_str(period_label) or "All Periods"
    sort_clean = clean_cell_str(sort_label) or "Issue Date"
    gen_date = datetime.date.today().strftime("%Y-%m-%d")
    grand_total = round(sum(clean_float(r.get("grand_total", 0.0)) for r in (records or [])), 2)

    story: List[Any] = []

    # 1. Title Banner with embedded NORPETCO logo
    title_tbl = _build_pdf_title_banner_with_logo(
        _p,
        title_text="Petromaint Agreement and Work Orders {CSA} — Filtered Work Orders Report",
        usable_w=usable_w,
        bold_font=bold_font,
        font_size=11.5,
        navy_bg=navy_bg,
    )
    story.append(title_tbl)
    story.append(Spacer(1, 5))

    # 2. Period Scope & Summary Metadata Table
    m_widths = [usable_w * 0.16, usable_w * 0.34, usable_w * 0.18, usable_w * 0.32]
    meta_data = [
        [
            _p("Period Scope:", font=bold_font, size=8.2, color=dark_text, align=TA_LEFT, col_w=m_widths[0]),
            _p(period_clean, font=bold_font, size=8.2, color=sub_bg, align=TA_LEFT, col_w=m_widths[1]),
            _p("Export Date:", font=bold_font, size=8.2, color=dark_text, align=TA_LEFT, col_w=m_widths[2]),
            _p(gen_date, font=reg_font, size=8.2, color=dark_text, align=TA_LEFT, col_w=m_widths[3]),
        ],
        [
            _p("Sort Order:", font=bold_font, size=8.2, color=dark_text, align=TA_LEFT, col_w=m_widths[0]),
            _p(sort_clean, font=reg_font, size=8.2, color=dark_text, align=TA_LEFT, col_w=m_widths[1]),
            _p("Work Orders / Total:", font=bold_font, size=8.2, color=dark_text, align=TA_LEFT, col_w=m_widths[2]),
            _p(f"{len(records or [])} W.O(s)  |  {grand_total:,.2f} EGP", font=bold_font, size=8.5, color=sub_bg, align=TA_LEFT, col_w=m_widths[3]),
        ],
    ]
    meta_tbl = Table(meta_data, colWidths=m_widths)
    meta_tbl.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.5, grid_clr),
                ("BACKGROUND", (0, 0), (0, -1), meta_lbl_bg),
                ("BACKGROUND", (2, 0), (2, -1), meta_lbl_bg),
                ("BACKGROUND", (1, 0), (1, -1), meta_val_bg),
                ("BACKGROUND", (3, 0), (3, -1), meta_val_bg),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    story.append(meta_tbl)
    story.append(Spacer(1, 7))

    # 3. Filtered Work Orders Table (9 columns including Location, Type, Duration)
    col_w = [
        usable_w * 0.035,  # #
        usable_w * 0.120,  # W.O Number
        usable_w * 0.085,  # Issued Date
        usable_w * 0.145,  # Project Name
        usable_w * 0.125,  # Location
        usable_w * 0.075,  # Type
        usable_w * 0.060,  # Duration
        usable_w * 0.115,  # Total Value (EGP)
        usable_w * 0.240,  # Work Description
    ]
    tbl_rows: List[List[Any]] = [
        [
            _p("#", font=bold_font, size=7.6, color=colors.white, align=TA_CENTER, col_w=col_w[0]),
            _p("Work Order No.", font=bold_font, size=7.6, color=colors.white, align=TA_CENTER, col_w=col_w[1]),
            _p("Issued Date", font=bold_font, size=7.6, color=colors.white, align=TA_CENTER, col_w=col_w[2]),
            _p("Project Name", font=bold_font, size=7.6, color=colors.white, align=TA_CENTER, col_w=col_w[3]),
            _p("Location", font=bold_font, size=7.6, color=colors.white, align=TA_CENTER, col_w=col_w[4]),
            _p("Type", font=bold_font, size=7.6, color=colors.white, align=TA_CENTER, col_w=col_w[5]),
            _p("Duration", font=bold_font, size=7.6, color=colors.white, align=TA_CENTER, col_w=col_w[6]),
            _p("Total Value (EGP)", font=bold_font, size=7.6, color=colors.white, align=TA_CENTER, col_w=col_w[7]),
            _p("Work Description", font=bold_font, size=7.6, color=colors.white, align=TA_CENTER, col_w=col_w[8]),
        ]
    ]
    style_cmds: List[Any] = [
        ("GRID", (0, 0), (-1, -1), 0.5, grid_clr),
        ("BACKGROUND", (0, 0), (-1, 0), sub_bg),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 3.5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3.5),
    ]

    for idx, rec in enumerate(records or [], start=1):
        wo_no = clean_cell_str(rec.get("wo_number") or "—")
        iss_dt = clean_cell_str(rec.get("issue_date") or "—")
        proj = clean_cell_str(rec.get("project_site") or "—")
        loc = clean_cell_str(rec.get("location") or "—")
        _wt_raw = clean_cell_str(rec.get("type") or rec.get("classification") or "")
        wtype = "—" if (not _wt_raw or _wt_raw == "لم يتم اختيار نوع") else _wt_raw
        wdur = clean_cell_str(rec.get("duration") or "—")
        gt_val = round(clean_float(rec.get("grand_total", 0.0)), 2)
        wdesc = clean_cell_str(rec.get("work_description") or "—")

        tbl_rows.append(
            [
                _p(str(idx), font=reg_font, size=7.4, align=TA_CENTER, col_w=col_w[0]),
                _p(wo_no, font=bold_font, size=7.4, align=TA_CENTER, col_w=col_w[1]),
                _p(iss_dt, font=reg_font, size=7.4, align=TA_CENTER, col_w=col_w[2]),
                _p(proj, font=reg_font, size=7.4, align=TA_RIGHT if _contains_arabic(proj) else TA_LEFT, col_w=col_w[3]),
                _p(loc, font=reg_font, size=7.4, align=TA_RIGHT if _contains_arabic(loc) else TA_LEFT, col_w=col_w[4]),
                _p(wtype, font=reg_font, size=7.4, align=TA_CENTER, col_w=col_w[5]),
                _p(wdur, font=reg_font, size=7.4, align=TA_CENTER, col_w=col_w[6]),
                _p(f"{gt_val:,.2f}", font=bold_font, size=7.4, align=TA_RIGHT, col_w=col_w[7]),
                _p(wdesc, font=reg_font, size=7.4, align=TA_RIGHT if _contains_arabic(wdesc) else TA_LEFT, col_w=col_w[8]),
            ]
        )
        if idx % 2 == 0:
            style_cmds.append(("BACKGROUND", (0, idx), (-1, idx), zebra_bg))

    # Grand Total Row
    gt_row_i = len(tbl_rows)
    tbl_rows.append(
        [
            _p("Grand Total (EGP)", font=bold_font, size=8.2, color=dark_text, align=TA_CENTER, col_w=sum(col_w[:7])),
            "", "", "", "", "", "",
            _p(f"{grand_total:,.2f}", font=bold_font, size=8.2, color=sub_bg, align=TA_RIGHT, col_w=col_w[7]),
            _p(f"{len(records or [])} Work Order(s)", font=bold_font, size=7.8, color=dark_text, align=TA_CENTER, col_w=col_w[8]),
        ]
    )
    style_cmds.extend(
        [
            ("SPAN", (0, gt_row_i), (6, gt_row_i)),
            ("BACKGROUND", (0, gt_row_i), (-1, gt_row_i), total_bg),
            ("LINEABOVE", (0, gt_row_i), (-1, gt_row_i), 1.0, navy_bg),
        ]
    )

    main_tbl = Table(tbl_rows, colWidths=col_w, repeatRows=1)
    main_tbl.setStyle(TableStyle(style_cmds))
    story.append(main_tbl)

    def _draw_sf_footer(canvas_obj: Any, doc_obj: Any) -> None:
        canvas_obj.saveState()
        canvas_obj.setFont(reg_font, 7.5)
        canvas_obj.setFillColor(colors.HexColor("#64748B"))
        canvas_obj.drawString(margin_x, 7 * mm, f"Filtered Work Orders — {period_clean}")
        canvas_obj.drawRightString(page_w - margin_x, 7 * mm, f"Page {doc_obj.page}")
        canvas_obj.restoreState()

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=margin_x,
        rightMargin=margin_x,
        topMargin=margin_top,
        bottomMargin=margin_bottom,
        title=f"Filtered Work Orders - {period_clean}",
        author="Petromaint Agreement and Work Orders {CSA}",
    )
    doc.build(story, onFirstPage=_draw_sf_footer, onLaterPages=_draw_sf_footer)
    buf.seek(0)
    return buf.getvalue()
