"""
file_parser.py  —  Excel ingestion layer

All previous fixes (FIX-01 through FIX-CA-09) are preserved unchanged.

Key capabilities
────────────────
RULE-09  Day-first Indian date parsing: tries DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY,
         DD MMM YYYY before falling back to pandas 'mixed' format.

RULE-10  add_fiscal_year_column(df, date_col) — inject 'Financial_Year' column
         in format "2024-25" (April–March).

RULE-11  format_date_cols_for_output(df) — convert datetime columns to
         DD/MM/YYYY string format before writing to Excel.

FIX-CA-08  Schema includes cat_values: {column: [unique vals]} for every
           low-cardinality object column (≤ 25 distinct values).

FIX-CA-09  Columns whose name contains "Indian Format" are never coerced to
           numeric — they hold formatted strings like "2,69,32,14,928".

NEW  refresh_sheets_from_disk() — re-reads ALL sheets from the saved workbook
     after any operation that may have created/modified sheets. This ensures
     newly created sheets (even if empty) are always detected in the in-memory
     dict and subsequent operations can reference them by name.
"""

import re
import warnings
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed, TimeoutError as FuturesTimeoutError


# ─── Column-name date-hint set ────────────────────────────────────────────────
_DATE_HINTS = frozenset({
    "date", "time", "dt",
    "timestamp", "created", "updated", "modified", "at",
})

# ─── Percentage pattern ───────────────────────────────────────────────────────
_PCT_RE = re.compile(r"^\s*-?\d+(\.\d+)?\s*%\s*$")

# ─── CA-specific patterns ─────────────────────────────────────────────────────
_GHOST_RE      = re.compile(r"[\xa0\u200b\u00ad\r\x00\ufeff]")
_CURRENCY_RE   = re.compile(r"^\s*(?:₹|Rs\.?\s*|INR\s*|\$\s*|€\s*)", re.IGNORECASE)
_PAREN_NEG_RE  = re.compile(r"^\s*\(([0-9,.\s]+)\)\s*$")
_NIL_VALUES    = frozenset({
    "nil", "n/a", "na", "n.a.", "n.a", "-", "—", "–", "−",
    ".", "..", "none", "not applicable", "not avail", "n/a.", "na.",
})

# FIX-CA-09: column name hints that signal Indian-formatted display strings
_INDIAN_FORMAT_RE = re.compile(r"indian\s*format", re.IGNORECASE)


# ══════════════════════════════════════════════════════════════════════════════
#  CA PREPROCESSING  (runs before dtype inference)
# ══════════════════════════════════════════════════════════════════════════════

def _ca_preprocess(df: pd.DataFrame) -> pd.DataFrame:
    """
    Runs all CA-specific cell-level fixes on string columns.
    Order matters: ghost → NIL → currency prefix → paren negatives → comma strip.
    """
    obj_cols = df.select_dtypes(include=["object", "string"]).columns.tolist()
    if not obj_cols:
        return df

    # FIX-CA-01: Strip ghost characters
    for col in obj_cols:
        df[col] = df[col].apply(
            lambda x: _GHOST_RE.sub(" ", str(x)).strip()
            if pd.notna(x) and str(x).strip() != "" else x
        )
    for col in obj_cols:
        df[col] = df[col].where(
            df[col].astype(str).str.strip() != "", other=None
        )

    # FIX-CA-02: NIL / dash / N/A → None
    for col in obj_cols:
        mask = df[col].astype(str).str.strip().str.lower().isin(_NIL_VALUES)
        df.loc[mask, col] = None

    # FIX-CA-03: Currency prefix strip (if ≥50% of non-null cells have it)
    for col in obj_cols:
        non_null = df[col].dropna().astype(str)
        if len(non_null) == 0:
            continue
        if non_null.str.match(_CURRENCY_RE).sum() / len(non_null) >= 0.50:
            df[col] = df[col].apply(
                lambda x: _CURRENCY_RE.sub("", str(x)).strip()
                if pd.notna(x) else x
            )

    # FIX-CA-04: Parenthetical negatives → numeric strings with minus sign
    for col in obj_cols:
        non_null = df[col].dropna().astype(str)
        if len(non_null) == 0:
            continue
        if non_null.str.match(_PAREN_NEG_RE).sum() > 0:
            def _fix_paren(val):
                if pd.isna(val):
                    return val
                m = _PAREN_NEG_RE.match(str(val).strip())
                if m:
                    inner = m.group(1).replace(",", "").replace(" ", "").strip()
                    return f"-{inner}"
                return val
            df[col] = df[col].apply(_fix_paren)

    # FIX-CA-05: Indian lakh comma strip
    # FIX-CA-09: skip columns whose name indicates they are display-formatted strings
    for col in obj_cols:
        if _INDIAN_FORMAT_RE.search(str(col)):
            continue
        non_null = df[col].dropna().astype(str).str.strip()
        if len(non_null) == 0:
            continue
        stripped = non_null.str.replace(",", "", regex=False)
        ratio = pd.to_numeric(stripped, errors="coerce").notna().sum() / len(non_null)
        if ratio >= 0.80:
            df[col] = df[col].apply(
                lambda x: str(x).replace(",", "").strip() if pd.notna(x) else x
            )

    return df


# ══════════════════════════════════════════════════════════════════════════════
#  DTYPE INFERENCE
# ══════════════════════════════════════════════════════════════════════════════

def _infer_dtypes(df: pd.DataFrame) -> pd.DataFrame:
    """
    Vectorised dtype inference — runs AFTER _ca_preprocess.
    • Percentage columns  → float (÷100)
    • Formula strings     → left as object
    • Numeric columns     → float (≤5% new NaN tolerance)
    • Date columns        → datetime (Indian day-first)
    • FIX-CA-09: Indian Format display columns are never coerced to numeric
    """
    col_lower  = {c: str(c).lower() for c in df.columns}
    date_cols  = [c for c, cl in col_lower.items() if any(h in cl for h in _DATE_HINTS)]
    skip_cols  = [c for c in df.columns if _INDIAN_FORMAT_RE.search(str(c))]
    other_cols = [c for c in df.columns if c not in date_cols and c not in skip_cols]

    for col in list(other_cols):
        s = df[col]
        if s.dtype != object:
            continue
        non_null = s.dropna()
        if len(non_null) == 0:
            continue
        pct_mask = non_null.astype(str).str.match(_PCT_RE)
        if pct_mask.sum() / len(non_null) >= 0.80:
            df[col] = (
                pd.to_numeric(
                    s.astype(str).str.replace("%", "", regex=False).str.strip(),
                    errors="coerce",
                ) / 100
            )
            other_cols.remove(col)
            continue
        formula_mask = non_null.astype(str).str.startswith("=")
        if formula_mask.sum() / len(non_null) >= 0.50:
            other_cols.remove(col)

    for col in df.select_dtypes(include=["object", "string"]).columns:
        df[col] = df[col].where(df[col].astype(str).str.strip() != "", other=None)

    if other_cols:
        numeric = df[other_cols].apply(pd.to_numeric, errors="coerce")
        for col in other_cols:
            orig_notna = df[col].notna().sum()
            conv_notna = numeric[col].notna().sum()
            if orig_notna > 0 and conv_notna >= orig_notna * 0.95:
                df[col] = numeric[col]

    for col in date_cols:
        df[col] = _parse_date_col_indian(df[col])

    return df


# ══════════════════════════════════════════════════════════════════════════════
#  RULE-09: DAY-FIRST DATE PARSER
# ══════════════════════════════════════════════════════════════════════════════

_INDIAN_DATE_FORMATS = [
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%d.%m.%Y",
    "%d %b %Y",
    "%d/%m/%y",
    "%d-%m-%y",
]


def _parse_date_col_indian(series: pd.Series) -> pd.Series:
    """
    RULE-09: Try each Indian date format in order.
    Returns the first format that parses ≥ 80% of non-null values.
    Falls back to pandas 'mixed' with dayfirst=True only if all formats fail.
    """
    if series.dtype != object:
        try:
            parsed = pd.to_datetime(series, format="mixed", dayfirst=True, errors="coerce")
            if parsed.notna().sum() > 0.5 * len(parsed):
                return parsed.dt.tz_localize(None) if hasattr(parsed.dtype, "tz") and parsed.dtype.tz else parsed
        except Exception:
            pass
        return series

    non_null = series.dropna()
    if len(non_null) == 0:
        return series

    for fmt in _INDIAN_DATE_FORMATS:
        try:
            parsed = pd.to_datetime(series, format=fmt, errors="coerce")
            hit_rate = parsed.notna().sum() / len(non_null)
            if hit_rate >= 0.80:
                if hasattr(parsed.dtype, "tz") and parsed.dtype.tz is not None:
                    parsed = parsed.dt.tz_convert(None)
                return parsed
        except Exception:
            continue

    try:
        parsed = pd.to_datetime(series, format="mixed", dayfirst=True, errors="coerce")
        if parsed.notna().sum() > 0.5 * len(non_null):
            if hasattr(parsed.dtype, "tz") and parsed.dtype.tz is not None:
                parsed = parsed.dt.tz_convert(None)
            return parsed
    except Exception:
        pass

    return series


# ══════════════════════════════════════════════════════════════════════════════
#  RULE-10: FISCAL YEAR COLUMN HELPER
# ══════════════════════════════════════════════════════════════════════════════

def add_fiscal_year_column(df: pd.DataFrame, date_col: str) -> pd.DataFrame:
    """
    RULE-10: Inject a 'Financial_Year' column computed from date_col.
    The column is added immediately after date_col.
    Indian fiscal year: April (month 4) → March (month 3) of next year.
      15/08/2024 → "2024-25"  |  10/02/2024 → "2023-24"
    """
    df = df.copy()
    dates = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True)
    if dates.notna().sum() == 0:
        warnings.warn(
            f"  [file_parser] add_fiscal_year_column: "
            f"'{date_col}' has no parseable dates — Financial_Year column not added."
        )
        return df

    def _fy(dt):
        if pd.isna(dt):
            return None
        y, m = dt.year, dt.month
        if m >= 4:
            return f"{y}-{str(y + 1)[-2:]}"
        return f"{y - 1}-{str(y)[-2:]}"

    fy_series = dates.apply(_fy)
    pos = df.columns.tolist().index(date_col) + 1
    df.insert(pos, "Financial_Year", fy_series)
    return df


# ══════════════════════════════════════════════════════════════════════════════
#  RULE-11: DATE OUTPUT FORMATTER
# ══════════════════════════════════════════════════════════════════════════════

def format_date_cols_for_output(df: pd.DataFrame) -> pd.DataFrame:
    """
    RULE-11: Convert all datetime columns to DD/MM/YYYY string format.
    Should be called just before writing the final Excel file.
    Does NOT mutate in place — returns a copy.
    """
    df = df.copy()
    for col in df.select_dtypes(include=["datetime64[ns]", "datetime64[ns, UTC]"]).columns:
        try:
            df[col] = df[col].dt.strftime("%d/%m/%Y")
        except Exception:
            pass
    return df


# ══════════════════════════════════════════════════════════════════════════════
#  MERGED CELL HELPER
# ══════════════════════════════════════════════════════════════════════════════

def _unmerge_and_ffill(filepath: str, sheet_name: str) -> pd.DataFrame | None:
    """
    FIX-01: For sheets with merged cells, read via openpyxl, unmerge by
    forward-filling the top-left value across the merged range.
    """
    try:
        from openpyxl import load_workbook
        wb = load_workbook(filepath, data_only=True)
        ws = wb[sheet_name]

        for merged_range in list(ws.merged_cells.ranges):
            min_row = merged_range.min_row
            min_col = merged_range.min_col
            fill_val = ws.cell(min_row, min_col).value
            ws.unmerge_cells(str(merged_range))
            for row in ws.iter_rows(
                min_row=min_row, max_row=merged_range.max_row,
                min_col=min_col, max_col=merged_range.max_col,
            ):
                for cell in row:
                    cell.value = fill_val

        data = ws.values
        cols = next(data, None)
        if cols is None:
            return None
        df = pd.DataFrame(data, columns=cols)
        wb.close()
        return df
    except Exception:
        return None


# ══════════════════════════════════════════════════════════════════════════════
#  HEADER DETECTION
# ══════════════════════════════════════════════════════════════════════════════

def _find_header_row(raw: pd.DataFrame) -> int:
    """
    FIX-02: Try rows 0–4 for the first row with ≥50% non-null string-like cells.
    FIX-05: Skip leading blank rows.
    """
    for i in range(min(5, len(raw))):
        row = raw.iloc[i]
        non_null = row.dropna()
        str_like = sum(1 for v in non_null if not str(v).strip().lstrip("-").replace(".", "").isdigit())
        if len(row) > 0 and str_like / len(row) >= 0.5:
            return i
    return 0


def _deduplicate_columns(cols: list[str]) -> list[str]:
    """FIX-03: Rename duplicate column names with _1, _2 suffixes."""
    seen: dict[str, int] = {}
    result = []
    for col in cols:
        if col not in seen:
            seen[col] = 0
            result.append(col)
        else:
            seen[col] += 1
            result.append(f"{col}_{seen[col]}")
    return result


def _normalise_col_name(x) -> str:
    return re.sub(r"\s+", " ", str(x).replace("\n", " ")).strip()


# ══════════════════════════════════════════════════════════════════════════════
#  CATEGORICAL VALUE SNAPSHOT  (FIX-CA-08)
# ══════════════════════════════════════════════════════════════════════════════

def _build_cat_values(df: pd.DataFrame, max_unique: int = 25) -> dict:
    """
    FIX-CA-08: Return {column: [sorted unique values]} for every object column
    with ≤ max_unique distinct non-null values.
    """
    cat: dict = {}
    for col in df.select_dtypes(include="object").columns:
        try:
            nuniq = df[col].nunique(dropna=True)
            if 0 < nuniq <= max_unique:
                vals = sorted(str(v) for v in df[col].dropna().unique())
                cat[col] = vals
        except Exception:
            pass
    return cat


# ══════════════════════════════════════════════════════════════════════════════
#  SINGLE-SHEET PARSER
# ══════════════════════════════════════════════════════════════════════════════

def _parse_one_sheet(filepath: str, engine: str, sheet_name: str) -> tuple:
    """Parse one sheet. Returns (sheet_name, data_dict) or (sheet_name, None)."""
    xl  = pd.ExcelFile(filepath, engine=engine)
    raw = xl.parse(sheet_name, header=None, dtype=str)

    if raw.empty:
        # Return an empty but valid structure so the sheet is still registered
        return sheet_name, _make_empty_sheet_entry()

    null_col_ratio = (raw.isna().all(axis=0).sum()) / max(len(raw.columns), 1)
    if null_col_ratio > 0.40 and engine != "openpyxl":
        unmerged = _unmerge_and_ffill(filepath, sheet_name)
        if unmerged is not None:
            raw = unmerged

    header_row = _find_header_row(raw)

    df = raw.iloc[header_row + 1:].copy()
    raw_col_names = raw.iloc[header_row].tolist()

    normalised  = [_normalise_col_name(x) for x in raw_col_names]
    df.columns  = _deduplicate_columns(normalised)

    df.reset_index(drop=True, inplace=True)
    df = df.loc[:, ~df.columns.str.startswith("Unnamed")]
    df.dropna(how="all", inplace=True)
    df.reset_index(drop=True, inplace=True)

    if df.empty:
        # Sheet exists but has no data rows — still register it
        return sheet_name, _make_empty_sheet_entry(columns=list(normalised))

    try:
        int_count = sum(1 for c in df.columns if str(c).strip().lstrip("-").isdigit())
        if int_count / max(len(df.columns), 1) > 0.8:
            warnings.warn(
                f"  [file_parser] Sheet '{sheet_name}': >80% column names look like "
                "integers — header row may have been missed."
            )
    except Exception:
        pass

    df = _ca_preprocess(df)
    df = _infer_dtypes(df)

    dup_count  = int(df.duplicated().sum())
    cat_values = _build_cat_values(df)

    return sheet_name, {
        "dataframe": df,
        "schema": {
            "columns":    list(df.columns),
            "dtypes":     df.dtypes.astype(str).to_dict(),
            "shape":      df.shape,
            "dup_rows":   dup_count,
            "cat_values": cat_values,
        },
        "sample": df.head(50).to_csv(index=False),
    }


def _make_empty_sheet_entry(columns: list | None = None) -> dict:
    """
    Return a valid sheet entry for an empty sheet so it is always registered
    in the sheets dict and can be referenced by the AI in subsequent operations.
    """
    df = pd.DataFrame(columns=columns or [])
    return {
        "dataframe": df,
        "schema": {
            "columns":    list(df.columns),
            "dtypes":     {},
            "shape":      (0, len(df.columns)),
            "dup_rows":   0,
            "cat_values": {},
        },
        "sample": "",
    }


# ══════════════════════════════════════════════════════════════════════════════
#  ENGINE SELECTION
# ══════════════════════════════════════════════════════════════════════════════

def _pick_engine(filepath: str) -> str:
    """
    FIX-04: Proper engine selection.
    calamine → openpyxl → xlrd (legacy .xls only).
    """
    ext = filepath.rsplit(".", 1)[-1].lower() if "." in filepath else "xlsx"

    try:
        import python_calamine  # noqa: F401
        return "calamine"
    except ImportError:
        pass

    if ext in ("xlsx", "xlsm", "xlam"):
        return "openpyxl"

    if ext == "xls":
        try:
            import xlrd  # noqa: F401
            return "xlrd"
        except ImportError:
            raise ImportError(
                "Cannot read .xls file: install python-calamine or xlrd==1.2.0"
            )

    return "openpyxl"


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN PARSER
# ══════════════════════════════════════════════════════════════════════════════

def parse_file(filepath: str) -> dict:
    """
    Parse every sheet in an Excel file into a structured dict.

    Returns
    -------
    {
        sheet_name: {
            "dataframe": pd.DataFrame,
            "schema":    {"columns": [...], "dtypes": {...}, "shape": (r, c),
                          "dup_rows": int, "cat_values": {col: [vals]}},
            "sample":    "<csv of first 50 rows>",
        },
        ...
    }

    Note: Empty sheets are included in the result (with 0-row DataFrames)
    so they can be referenced in subsequent operations.

    Raises
    ------
    ValueError  — password-protected, or unsupported file
    """
    try:
        engine     = _pick_engine(filepath)
        sheet_names = pd.ExcelFile(filepath, engine=engine).sheet_names
    except Exception as e:
        msg = str(e).lower()
        if "encrypted" in msg or "password" in msg or "decrypt" in msg:
            raise ValueError(
                f"'{filepath}' appears to be password-protected. "
                "Remove the password in Excel (File → Info → Protect Workbook → "
                "Encrypt with Password → clear it) and try again."
            ) from e
        raise

    max_workers = min(8, len(sheet_names))
    results: dict = {}

    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        futures = {
            pool.submit(_parse_one_sheet, filepath, engine, name): name
            for name in sheet_names
        }
        for fut in as_completed(futures):
            name = futures[fut]
            try:
                _, data = fut.result(timeout=60)
                if data is not None:
                    results[name] = data
            except FuturesTimeoutError:
                warnings.warn(f"  [file_parser] Sheet '{name}' timed out — skipped.")
            except Exception as e:
                warnings.warn(f"  [file_parser] Sheet '{name}' failed ({e}) — skipped.")

    if not results:
        raise ValueError(
            f"No readable sheets found in '{filepath}'. "
            "The file may be password-protected, empty, or in an unsupported format."
        )

    order = {name: i for i, name in enumerate(sheet_names)}
    return dict(sorted(results.items(), key=lambda kv: order.get(kv[0], 999)))


# ══════════════════════════════════════════════════════════════════════════════
#  SHEET REFRESH  (new — fixes empty/new sheet detection after operations)
# ══════════════════════════════════════════════════════════════════════════════

def refresh_sheets_from_disk(filepath: str, current_sheets: dict) -> dict:
    """
    Re-read ALL sheets from the saved workbook and merge with current in-memory state.

    Why this is needed
    ──────────────────
    After an AI operation (e.g. "copy 100 rows to a new sheet"), the new sheet
    exists on disk but is NOT in current_sheets because the AI only updated the
    in-memory dict. This function:

    1. Opens the saved workbook and lists all sheet names on disk.
    2. For sheets that already exist in current_sheets → keeps in-memory version
       (which is the most up-to-date after the operation).
    3. For NEW sheets not in current_sheets → reads them from disk and adds them.
    4. Removes from current_sheets any sheets that were deleted from disk.

    Returns the refreshed dict in disk sheet order.
    """
    try:
        engine      = _pick_engine(filepath)
        sheet_names = pd.ExcelFile(filepath, engine=engine).sheet_names
    except Exception as e:
        warnings.warn(f"  [file_parser] refresh_sheets_from_disk failed: {e}")
        return current_sheets

    refreshed: dict = {}
    new_sheets: list[str] = []

    for name in sheet_names:
        if name in current_sheets:
            # Keep in-memory version (most current after operation)
            refreshed[name] = current_sheets[name]
        else:
            # New sheet written to disk — read it
            new_sheets.append(name)

    if new_sheets:
        for sheet_name in new_sheets:
            try:
                _, data = _parse_one_sheet(filepath, engine, sheet_name)
                if data is not None:
                    refreshed[sheet_name] = data
                    r, c = data["schema"]["shape"]
                    print(
                        f"   [refresh] New sheet detected on disk: "
                        f"'{sheet_name}' ({r:,} rows × {c} cols)"
                    )
            except Exception as e:
                warnings.warn(f"  [file_parser] Could not read new sheet '{sheet_name}': {e}")
                # Register it as empty so it's still referenceable
                refreshed[sheet_name] = _make_empty_sheet_entry()
                print(f"   [refresh] New empty sheet registered: '{sheet_name}'")

    removed = [n for n in current_sheets if n not in sheet_names]
    if removed:
        for name in removed:
            print(f"   [refresh] Sheet '{name}' was removed from workbook — dropping from memory.")

    order = {name: i for i, name in enumerate(sheet_names)}
    return dict(sorted(refreshed.items(), key=lambda kv: order.get(kv[0], 999)))


# ══════════════════════════════════════════════════════════════════════════════
#  HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Trim whitespace and normalise internal spaces in all string columns."""
    for col in df.select_dtypes(include=["object", "string"]).columns:
        df[col] = (
            df[col]
            .str.strip()
            .str.replace(r"\s+", " ", regex=True)
            .str.replace(r"[\r\n]+", " ", regex=True)
        )
    return df


def rebuild_sheets_meta(sheets_dict: dict) -> dict:
    """
    Rebuild the full metadata wrapper from a plain {name: DataFrame} dict.
    Handles the case where some values are already the full meta-dict (idempotent).
    Preserves cat_values in schema if already present.
    """
    rebuilt = {}
    for name, val in sheets_dict.items():
        if isinstance(val, dict) and "dataframe" in val:
            rebuilt[name] = val
            continue
        df = val
        if not isinstance(df, pd.DataFrame):
            continue
        dup_count  = int(df.duplicated().sum())
        cat_values = _build_cat_values(df)
        rebuilt[name] = {
            "dataframe": df,
            "schema": {
                "columns":    list(df.columns),
                "dtypes":     df.dtypes.astype(str).to_dict(),
                "shape":      df.shape,
                "dup_rows":   dup_count,
                "cat_values": cat_values,
            },
            "sample": df.head(50).to_csv(index=False),
        }
    return rebuilt