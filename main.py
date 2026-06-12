"""
main.py  —  Excel AI orchestration layer

AI backend  : DeepSeek  (deepseek-chat / DeepSeek V3)
Get an API key at https://platform.deepseek.com → API Keys
Set env var : DEEPSEEK_API_KEY=sk-...   (or paste in config.py)

Key behaviours
──────────────
• Two-stage AI pipeline (Resolver → Coder) for robust column name handling.
• After every save/execute, the workbook is re-read from disk so newly
  created sheets (including empty ones) are always registered in memory.
• Row transfers correctly update BOTH source and destination sheets.
• 8192 output tokens per AI call.
• Audit log written next to the source file.
• CA diagnostic health report on file load.
• Smart versioning: {base}_{YYYYMMDD_HHMMSS}_v{N}.xlsx
• 7-day auto-cleanup of old versioned outputs.
• Original file is NEVER modified — all changes go to versioned copies.
"""

import os
import re
import time
import shutil
from datetime import datetime, timedelta

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from file_parser import parse_file, rebuild_sheets_meta, refresh_sheets_from_disk
from deepseek_client import (
    get_code_from_deepseek,
    make_corrector,
    detect_operation_type,
    print_session_tokens,
    resolve_column_name,
    normalise_lakh_crore,
)
from code_executor import execute_code
from config import MODEL_CFG, BACKEND, FILE_RETENTION_DAYS, LARGE_FILE_BYTES

import tkinter as tk
from tkinter import filedialog

try:
    import xlsxwriter
    _XLSXWRITER = True
except ImportError:
    _XLSXWRITER = False
    print("  [warn] xlsxwriter not installed — pip install xlsxwriter")


# ══════════════════════════════════════════════════════════════════════════════
#  FILE PICKER
# ══════════════════════════════════════════════════════════════════════════════

def pick_file() -> str:
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askopenfilename(
        title="Select your Excel file",
        filetypes=[("Excel files", "*.xlsx *.xls *.xlsm")],
    )
    root.destroy()
    return path


# ══════════════════════════════════════════════════════════════════════════════
#  CA DIAGNOSTIC HEALTH REPORT
# ══════════════════════════════════════════════════════════════════════════════

_PAN_RE      = re.compile(r"\b[A-Z]{5}[0-9]{4}[A-Z]\b")
_AADHAAR_RE  = re.compile(r"\b[2-9][0-9]{11}\b")
_VERSION_FLAGS = re.compile(
    r"\b(final|v\d+|copy|old|backup|new|latest|actual|revised|draft|temp|bkp)\b",
    re.IGNORECASE,
)
_TOTAL_LABELS = re.compile(r"\b(total|subtotal|grand total|net|sum)\b", re.IGNORECASE)


def _detect_embedded_images(filepath: str) -> int:
    try:
        wb    = load_workbook(filepath, data_only=True)
        total = sum(len(ws._images) for ws in wb.worksheets)
        wb.close()
        return total
    except Exception:
        return -1


def _detect_pivot_sheets(filepath: str) -> list[str]:
    pivot_sheets = []
    try:
        wb = load_workbook(filepath, data_only=True)
        for ws in wb.worksheets:
            if re.search(r"\b(pivot|pt|summary|pvt)\b", ws.title, re.IGNORECASE):
                pivot_sheets.append(ws.title)
        wb.close()
    except Exception:
        pass
    return pivot_sheets


def _check_suspicious_totals(df: pd.DataFrame) -> list[str]:
    suspect_cols = []
    if len(df) < 3:
        return suspect_cols
    for col in df.select_dtypes(include="number").columns:
        series = pd.to_numeric(df[col], errors="coerce").dropna()
        if len(series) < 3:
            continue
        last_val  = series.iloc[-1]
        above_sum = series.iloc[:-1].sum()
        if abs(last_val) > 0 and abs(last_val - above_sum) / max(abs(above_sum), 1) < 0.01:
            suspect_cols.append(col)
    return suspect_cols


def _scan_sensitive_data(df: pd.DataFrame) -> dict:
    hits: dict = {}
    for col in df.select_dtypes(include="object").columns:
        col_str  = df[col].dropna().astype(str)
        col_hits = []
        if col_str.str.contains(_PAN_RE).sum() > 0:
            col_hits.append("PAN")
        if col_str.str.contains(_AADHAAR_RE).sum() > 0:
            col_hits.append("Aadhaar-like")
        if col_hits:
            hits[col] = col_hits
    return hits


def run_diagnostic_report(filepath: str, sheets: dict) -> None:
    print(f"\n{'─' * 62}")
    print("  📋  CA FILE HEALTH REPORT")
    print(f"{'─' * 62}")
    issues: list[str] = []
    ok:     list[str] = []

    basename = os.path.basename(filepath)
    if _VERSION_FLAGS.search(os.path.splitext(basename)[0]):
        issues.append(
            f"⚠  Filename '{basename}' looks like a draft/copy — "
            "confirm this is the correct, latest file before making changes."
        )
    else:
        ok.append("Filename looks clean — no draft/copy/final markers.")

    if filepath.lower().endswith(".xlsm"):
        issues.append(
            "⚠  .xlsm file detected — contains macros/VBA. "
            "This tool does NOT modify VBA. Data edits will save as .xlsx (VBA stripped). "
            "Keep the original .xlsm as backup."
        )

    img_count = _detect_embedded_images(filepath)
    if img_count > 5:
        issues.append(
            f"⚠  {img_count} embedded image(s) detected — file may be slow to save."
        )
    elif img_count >= 0:
        ok.append(f"Embedded images: {img_count} — fine.")

    pivot_sheets = _detect_pivot_sheets(filepath)
    if pivot_sheets:
        issues.append(
            f"⚠  Likely pivot-table sheet(s): {pivot_sheets}. "
            "These may have stale data — refresh in Excel before editing."
        )

    for sheet_name, data in sheets.items():
        df        = data["dataframe"]
        dup_count = data["schema"].get("dup_rows", 0)

        if dup_count > 0:
            issues.append(
                f"⚠  Sheet '{sheet_name}': {dup_count} duplicate row(s) detected. "
                "Ask: 'remove duplicate rows in [sheet]' to fix."
            )

        suspect_cols = _check_suspicious_totals(df)
        if suspect_cols:
            issues.append(
                f"⚠  Sheet '{sheet_name}': columns {suspect_cols} may have a "
                "manual total row mixed into data."
            )

        sensitive = _scan_sensitive_data(df)
        if sensitive:
            for col, types in sensitive.items():
                issues.append(
                    f"🔒  Sheet '{sheet_name}', column '{col}': "
                    f"contains {'/'.join(types)} numbers — handle with care."
                )

        for col in df.columns:
            if _TOTAL_LABELS.search(str(col)):
                ok.append(
                    f"Sheet '{sheet_name}': column '{col}' looks like a total column — "
                    "verify these are formula-driven, not manual."
                )

    if issues:
        for issue in issues:
            print(f"  {issue}")
    if ok and not issues:
        for item in ok:
            print(f"  ✅  {item}")
    elif not issues:
        print("  ✅  No obvious problems detected.")

    print(f"{'─' * 62}\n")


# ══════════════════════════════════════════════════════════════════════════════
#  SMART VERSIONING
# ══════════════════════════════════════════════════════════════════════════════

def _base_path(filepath: str) -> str:
    base, _ = os.path.splitext(filepath)
    return re.sub(r"_v\d+$", "", base)


def get_next_version_path(filepath: str) -> str:
    """
    Output filename: {base}_{YYYYMMDD_HHMMSS}_v{N}.xlsx
    Files from different sessions never overwrite each other.
    """
    base      = _base_path(filepath)
    datestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    stamped_base = f"{base}_{datestamp}"
    v = 1
    while os.path.exists(f"{stamped_base}_v{v}.xlsx"):
        v += 1
    return f"{stamped_base}_v{v}.xlsx"


def undo_last_version(filepath: str):
    base = _base_path(filepath)
    v = 0
    while os.path.exists(f"{base}_v{v + 1}.xlsx"):
        v += 1
    if v == 0:
        return None, "No saved versions to undo."
    target = f"{base}_v{v}.xlsx"
    os.remove(target)
    if v == 1:
        return filepath, "Undone v1 — reverted to the original unsaved state."
    prev = f"{base}_v{v - 1}.xlsx"
    return prev, f"Undone — reverted to v{v - 1}."


# ══════════════════════════════════════════════════════════════════════════════
#  AUDIT LOGGING
# ══════════════════════════════════════════════════════════════════════════════

def _log_path(filepath: str) -> str:
    return _base_path(filepath) + "_session_log.txt"


def _log_session_start(log_path: str, source: str) -> None:
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(f"\n{'#' * 62}\n")
        f.write(f"# SESSION STARTED : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"# Source File     : {source}\n")
        f.write(f"# AI Backend      : {BACKEND.upper()}\n")
        f.write(f"{'#' * 62}\n")


def write_audit_log(
    log_path:      str,
    step_num:      int,
    instruction:   str,
    code:          str,
    success:       bool,
    error=None,
    version_saved=None,
) -> None:
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(f"\n{'=' * 62}\n")
        label = f"Step {step_num:02d}" if step_num > 0 else "CHECKPOINT"
        f.write(f"{label} | {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"Status      : {'SUCCESS' if success else 'FAILED'}\n")
        if version_saved:
            f.write(f"Saved As    : {version_saved}\n")
        if error:
            f.write(f"Error       : {error}\n")
        if instruction:
            f.write(f"Instruction :\n  {instruction}\n")
        if code:
            f.write(f"Code        :\n{'-' * 40}\n{code}\n{'-' * 40}\n")


# ══════════════════════════════════════════════════════════════════════════════
#  CELL SANITISER
# ══════════════════════════════════════════════════════════════════════════════

def _sanitise(val):
    if val is pd.NaT or val is None:
        return None
    if isinstance(val, float) and pd.isna(val):
        return None
    if hasattr(val, "item"):
        val = val.item()
    if hasattr(val, "tzinfo") and val.tzinfo is not None:
        try:
            val = val.astimezone(None).replace(tzinfo=None)
        except Exception:
            return str(val)
    if hasattr(val, "year") and not (1 <= val.year <= 9999):
        return str(val)
    return val


def _strip_tz(df: pd.DataFrame) -> pd.DataFrame:
    for col in df.select_dtypes(include=["datetimetz"]).columns:
        df[col] = df[col].dt.tz_convert(None)
    return df


# ══════════════════════════════════════════════════════════════════════════════
#  FAST WRITER
# ══════════════════════════════════════════════════════════════════════════════

def _fast_write_xlsx(sheets: dict, output_path: str) -> None:
    if _XLSXWRITER:
        _xlsxwriter_write(sheets, output_path)
    else:
        _openpyxl_write_new(sheets, output_path)


def _xlsxwriter_write(sheets: dict, output_path: str) -> None:
    import xlsxwriter as _xlw
    wb = _xlw.Workbook(output_path, {
        "constant_memory":    True,
        "strings_to_numbers": False,
        "strings_to_dates":   False,
    })
    dt_fmt = wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss"})

    for sheet_name, data in sheets.items():
        df = _strip_tz(data["dataframe"].reset_index(drop=True).copy())
        ws = wb.add_worksheet(str(sheet_name)[:31])

        for c, col_name in enumerate(df.columns):
            ws.write(0, c, str(col_name))

        for r, tup in enumerate(df.itertuples(index=False, name=None), start=1):
            for c, raw in enumerate(tup):
                val = _sanitise(raw)
                if val is None:
                    ws.write_blank(r, c, None)
                elif hasattr(val, "strftime"):
                    ws.write_datetime(r, c, val, dt_fmt)
                else:
                    ws.write(r, c, val)
    wb.close()


def _openpyxl_write_new(sheets: dict, output_path: str) -> None:
    from openpyxl import Workbook
    wb = Workbook(write_only=True)
    for sheet_name, data in sheets.items():
        df = _strip_tz(data["dataframe"].reset_index(drop=True).copy())
        ws = wb.create_sheet(str(sheet_name)[:31])
        ws.append(list(df.columns))
        for tup in df.itertuples(index=False, name=None):
            ws.append([_sanitise(v) for v in tup])
    wb.save(output_path)


# ══════════════════════════════════════════════════════════════════════════════
#  IN-PLACE DATA UPDATE  (preserves all cell formatting)
# ══════════════════════════════════════════════════════════════════════════════

def _update_data_inplace(wb, sheets: dict) -> None:
    """
    Update an open workbook with in-memory DataFrames.
    Creates new sheets if they don't exist yet.
    Updates existing sheets row by row, preserving formatting.
    Deletes extra rows if the new DataFrame is shorter.
    """
    for sheet_name, data in sheets.items():
        df    = _strip_tz(data["dataframe"].reset_index(drop=True).copy())
        title = str(sheet_name)[:31]

        if title not in wb.sheetnames:
            ws = wb.create_sheet(title)
            if len(df.columns) > 0:
                ws.append(list(df.columns))
            for tup in df.itertuples(index=False, name=None):
                ws.append([_sanitise(v) for v in tup])
            continue

        ws        = wb[title]
        new_nrows = len(df)
        old_nrows = max(ws.max_row - 1, 0)

        # Write / update column headers
        for c, col_name in enumerate(df.columns, start=1):
            ws.cell(1, c).value = col_name

        # Overwrite existing rows
        overlap = min(new_nrows, old_nrows)
        for r, tup in enumerate(
            df.head(overlap).itertuples(index=False, name=None), start=2
        ):
            for c, raw in enumerate(tup, start=1):
                ws.cell(r, c).value = _sanitise(raw)

        # Append new rows (if DataFrame grew)
        if new_nrows > old_nrows:
            for r, tup in enumerate(
                df.iloc[old_nrows:].itertuples(index=False, name=None),
                start=old_nrows + 2,
            ):
                for c, raw in enumerate(tup, start=1):
                    ws.cell(r, c).value = _sanitise(raw)

        # Delete excess rows (if DataFrame shrank — e.g. rows were transferred out)
        elif new_nrows < old_nrows:
            ws.delete_rows(new_nrows + 2, old_nrows - new_nrows)

        # Update any Excel table references to match new range
        last_col = get_column_letter(max(ws.max_column, len(df.columns)))
        new_ref  = f"A1:{last_col}{new_nrows + 1}"
        for tbl in ws.tables.values():
            tbl.ref = new_ref


# ══════════════════════════════════════════════════════════════════════════════
#  SAVE OUTPUT
# ══════════════════════════════════════════════════════════════════════════════

def save_output(
    sheets:              dict,
    output_path:         str,
    source_path:         str | None = None,
    preserve_formatting: bool = False,
) -> None:
    try:
        if os.path.exists(output_path):
            wb = load_workbook(output_path)
            _update_data_inplace(wb, sheets)
            wb.save(output_path)

        elif preserve_formatting and source_path and os.path.exists(source_path):
            shutil.copy2(source_path, output_path)
            wb = load_workbook(output_path)
            _update_data_inplace(wb, sheets)
            wb.save(output_path)

        else:
            _fast_write_xlsx(sheets, output_path)

    except PermissionError:
        print(
            f"\n  Cannot save — '{os.path.basename(output_path)}' is open in Excel. "
            "Close it and try again."
        )
        raise


# ══════════════════════════════════════════════════════════════════════════════
#  OPERATION DETECTION
# ══════════════════════════════════════════════════════════════════════════════

_PRESAVE_KEYWORDS = [
    "table", "highlight", "color", "colour", "bold", "italic", "font",
    "border", "fill", "data bar", "freeze",
    "conditional formatting", "shade", "background",
    "chart", "plot", "graph", "pie", "histogram", "visualize",
    "bar chart", "line chart", "scatter", "heatmap",
    "drop-down", "dropdown", "data validation", "validate",
    "allow only", "limit to", "lock cell",
]


def needs_presave(instruction: str) -> bool:
    lower = instruction.lower()
    return any(k in lower for k in _PRESAVE_KEYWORDS)


_OPENPYXL_MARKERS = (
    "load_workbook",
    "iter_rows",
    "ws.cell(",
    "wb.save(",
    "pd.read_excel(filepath",
    "pd.ExcelWriter(",
)


def _code_uses_openpyxl(code: str) -> bool:
    return any(m in code for m in _OPENPYXL_MARKERS)


# ══════════════════════════════════════════════════════════════════════════════
#  SHEET NAME SANITISER
# ══════════════════════════════════════════════════════════════════════════════

def sanitize_sheet_names(code: str, sheets: dict) -> str:
    if not sheets:
        return code

    real_names = list(sheets.keys())
    primary    = real_names[0]
    lower_map  = {n.lower(): n for n in real_names}

    def resolve(name: str) -> str:
        if name in real_names:
            return name
        lname = name.lower()
        if lname in lower_map:
            return lower_map[lname]
        for real in real_names:
            if lname in real.lower() or real.lower() in lname:
                return real
        return primary

    def _sub(m: re.Match) -> str:
        full  = m.group(0)
        quote = m.group(1)
        name  = m.group(2)
        resolved = resolve(name)
        if resolved == name:
            return full
        return full.replace(f"{quote}{name}{quote}", f"{quote}{resolved}{quote}", 1)

    code = re.sub(r'(?:wb|sheets)\[([\'"])(.*?)\1\]', _sub, code)
    code = re.sub(r'(?:wb|sheets)\.get\(([\'"])(.*?)\1', _sub, code)
    return code


# ══════════════════════════════════════════════════════════════════════════════
#  HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def print_sheet_summary(sheets: dict) -> None:
    for name, data in sheets.items():
        r, c = data["schema"]["shape"]
        print(f"   '{name}':  {r:,} rows × {c} cols")


def _banner(text: str, width: int = 62) -> None:
    print(f"\n{'=' * width}\n  {text}\n{'=' * width}")


# ══════════════════════════════════════════════════════════════════════════════
#  LARGE FILE WARNING
# ══════════════════════════════════════════════════════════════════════════════

def _check_file_size(filepath: str) -> bool:
    try:
        size_bytes = os.path.getsize(filepath)
    except OSError:
        return True

    if size_bytes <= LARGE_FILE_BYTES:
        return True

    size_mb = size_bytes / (1024 * 1024)
    print(
        f"\n  ⚠  Large file detected — {size_mb:.1f} MB  (limit: 100 MB)\n"
        f"     Processing a file this large may be slow.\n"
        f"     Options:\n"
        f"       [1] Process full file  (may be slow)\n"
        f"       [2] Process first 10,000 rows only  (faster, recommended)\n"
        f"       [3] Cancel"
    )
    choice = input("  Your choice [1/2/3]: ").strip()
    if choice == "3":
        return False
    if choice == "2":
        return "truncate"
    return True


# ══════════════════════════════════════════════════════════════════════════════
#  7-DAY FILE CLEANUP
# ══════════════════════════════════════════════════════════════════════════════

def _cleanup_old_files(filepath: str, days: int = FILE_RETENTION_DAYS) -> None:
    """
    Delete versioned outputs and session logs older than `days` days.
    Only touches files in the same directory as `filepath`.
    """
    folder  = os.path.dirname(os.path.abspath(filepath))
    cutoff  = datetime.now() - timedelta(days=days)
    deleted = 0

    _OLD_FILE_RE = re.compile(
        r"_v\d+\.xlsx$|_session_log\.txt$|_errors\.txt$",
        re.IGNORECASE,
    )

    for fname in os.listdir(folder):
        if not _OLD_FILE_RE.search(fname):
            continue
        fpath = os.path.join(folder, fname)
        try:
            mtime = datetime.fromtimestamp(os.path.getmtime(fpath))
            if mtime < cutoff:
                os.remove(fpath)
                deleted += 1
        except OSError:
            pass

    if deleted:
        print(f"  🗑  Cleaned up {deleted} old file(s) older than {days} days.")


# ══════════════════════════════════════════════════════════════════════════════
#  COLUMN GUARD
#  Before queuing an instruction, check for quoted column names that don't exist.
# ══════════════════════════════════════════════════════════════════════════════

def _column_guard(instruction: str, sheets: dict) -> str:
    """
    Scan the instruction for quoted column names that don't exist in any sheet.
    Suggests the closest match and asks the user to confirm before proceeding.
    Returns the (possibly corrected) instruction.
    """
    all_cols       = {c for data in sheets.values() for c in data["schema"]["columns"]}
    all_cols_lower = {c.lower() for c in all_cols}
    quoted_terms   = re.findall(r"['\"]([^'\"]{3,})['\"]", instruction)

    for term in quoted_terms:
        if term in all_cols:
            continue
        if term.lower() in all_cols_lower:
            continue

        suggestion = resolve_column_name(term, sheets)
        if suggestion and suggestion != term:
            print(
                f"\n  ⚠  Column '{term}' not found in any sheet.\n"
                f"     Closest match: '{suggestion}'\n"
                f"     Available columns: {sorted(all_cols)[:10]}{'…' if len(all_cols)>10 else ''}"
            )
            confirm = input(
                f"  Use '{suggestion}' instead of '{term}'? [Y/n]: "
            ).strip().lower()
            if confirm in ("", "y", "yes"):
                instruction = instruction.replace(f"'{term}'", f"'{suggestion}'")
                instruction = instruction.replace(f'"{term}"', f'"{suggestion}"')
                print(f"  Instruction updated: {instruction[:120]}")
        elif suggestion is None:
            print(
                f"\n  ⚠  '{term}' doesn't match any column in any sheet.\n"
                f"     Available columns: {sorted(all_cols)[:15]}\n"
                f"     Please rephrase using an exact column name, or press Enter to continue anyway."
            )
            input("  Press Enter to continue or Ctrl+C to cancel: ")

    return instruction


# ══════════════════════════════════════════════════════════════════════════════
#  FULL CONTEXT BUILDER  (for self-corrector)
# ══════════════════════════════════════════════════════════════════════════════

def _build_full_context(sheets: dict) -> str:
    ctx = ""
    for name, data in sheets.items():
        rows, _cols = data["schema"]["shape"]
        sample_rows = 10 if rows > 500 else 30
        sample_csv  = data["dataframe"].head(sample_rows).to_csv(index=False)

        cat_values = data["schema"].get("cat_values", {})
        cat_str = ""
        if cat_values:
            cat_str = "Categorical column values:\n"
            for col, vals in cat_values.items():
                display = vals[:10]
                more    = f" … +{len(vals)-10} more" if len(vals) > 10 else ""
                cat_str += f"  '{col}': {display}{more}\n"

        ctx += (
            f"\nSheet: {name}\n"
            f"Exact column names: {data['schema']['columns']}\n"
            f"Dtypes: {data['schema']['dtypes']}\n"
            f"Shape: {data['schema']['shape']}\n"
            f"{cat_str}"
            f"Sample (first {sample_rows} rows):\n{sample_csv}\n---\n"
        )
    return ctx


# ══════════════════════════════════════════════════════════════════════════════
#  ERROR HINT
# ══════════════════════════════════════════════════════════════════════════════

def _error_hint(error: str) -> str:
    e = error.lower()

    if "matplotlib" in e and ("modulenotfounderror" in e or "no module" in e):
        return (
            "matplotlib is not installed. "
            "The chart operation has been rewritten to use openpyxl BarChart. "
            "Retry the same instruction."
        )
    if "nonetype" in e and "operand" in e:
        return (
            "A column has None values — likely openpyxl was used for a data op. "
            "Try adding 'use pandas only, no openpyxl' to your instruction."
        )
    if "nameerror" in e and "is not defined" in e:
        import re as _re
        m = _re.search(r"name '(\w+)' is not defined", error)
        missing = m.group(1) if m else "a symbol"
        return f"'{missing}' was used but not imported. Add 'import all required symbols explicitly'."
    if "filenotfounderror" in e or "no such file or directory" in e:
        return "AI hardcoded a fake filepath. Retry — this is auto-corrected."
    if "not a valid coordinate" in e:
        return "ws['column_name'] was used — openpyxl does not support this. Try: 'use pandas only'."
    if "read_excel" in e:
        return "pd.read_excel used instead of sheets dict — retrying should auto-fix this."
    if "excelwriter" in e:
        return "pd.ExcelWriter used — retrying should auto-fix this."
    if "not in list" in e or ("valueerror" in e and "index" in e):
        return "A column name was not found — check spelling or be more explicit."
    if "keyerror" in e:
        return (
            "A sheet or column key was not found — the AI used a name that doesn't exist. "
            "Rephrase using the exact column names shown in the sheet summary above."
        )
    if "argmin" in e or "argmax" in e:
        return (
            "Filter produced an empty result — the value you're filtering on may not exist. "
            "Check the exact spelling of the filter value."
        )
    if "permissionerror" in e:
        return "The file is open in Excel. Close it and retry."
    return "Try rephrasing with more specific column names."


# ══════════════════════════════════════════════════════════════════════════════
#  EXECUTE QUEUED STEPS
# ══════════════════════════════════════════════════════════════════════════════

def execute_queued(
    queued:          list,
    sheets:          dict,
    output_path:     str,
    log_path:        str,
    source_filepath: str,
    step_offset:     int = 0,
    prior_had_formatting: bool = False,
) -> tuple:
    completed        = 0
    had_file_ops     = prior_had_formatting
    last_op_was_file = False
    data_ops_ran     = False

    for idx, (instruction, code) in enumerate(queued, start=1):
        step_num = step_offset + idx
        print(f"\n  Step {step_num}: {instruction!r}")

        # ── Formatting / chart / validation ops ──────────────────────────────
        if needs_presave(instruction):
            if not os.path.exists(output_path):
                try:
                    if data_ops_ran:
                        print("     Writing data with fast writer...")
                        _fast_write_xlsx(sheets, output_path)
                    else:
                        print("     Copying source to preserve all formatting...")
                        shutil.copy2(source_filepath, output_path)
                except PermissionError:
                    msg = "PermissionError: file is open in Excel"
                    print(f"     Skipping step {step_num} — {msg}")
                    write_audit_log(log_path, step_num, instruction, code, False, error=msg)
                    continue

            try:
                wb_sync = load_workbook(output_path)
                _update_data_inplace(wb_sync, sheets)
                wb_sync.save(output_path)
            except Exception as sync_exc:
                print(f"     [warn] pre-sync failed ({sync_exc}) — proceeding")

            try:
                corrector = make_corrector(instruction, _build_full_context(sheets), MODEL_CFG)
                result_sheets, error = execute_code(sheets, code, output_path,
                                                    corrector=corrector)
            except RuntimeError as rte:
                print(f"     [rate-limit] {rte}")
                print("     Skipping this step — rerun it after a minute.")
                write_audit_log(log_path, step_num, instruction, code, False, error=str(rte))
                continue

            if error:
                print(f"     Error: {error}")
                print(f"     Hint : {_error_hint(error)}")
                write_audit_log(log_path, step_num, instruction, code, False, error=error)
            else:
                print("     Done.")
                write_audit_log(log_path, step_num, instruction, code, True)
                completed        += 1
                had_file_ops      = True
                last_op_was_file  = True
                # Refresh from disk to catch any new sheets created by formatting ops
                if os.path.exists(output_path):
                    sheets = refresh_sheets_from_disk(output_path, sheets)

        # ── Pure data ops ─────────────────────────────────────────────────────
        else:
            if _code_uses_openpyxl(code):
                print(
                    "     [warn] Data op code contains openpyxl — "
                    "auto-strip and self-corrector will attempt to fix it."
                )

            try:
                corrector = make_corrector(instruction, _build_full_context(sheets), MODEL_CFG)
                result_sheets, error = execute_code(sheets, code, output_path,
                                                    corrector=corrector)
            except RuntimeError as rte:
                print(f"     [rate-limit] {rte}")
                print("     Skipping this step — rerun it after a minute.")
                write_audit_log(log_path, step_num, instruction, code, False, error=str(rte))
                continue

            if error:
                print(f"     Error: {error}")
                print(f"     Hint : {_error_hint(error)}")
                print("     Skipping — try rephrasing the instruction.")
                write_audit_log(log_path, step_num, instruction, code, False, error=error)
                continue

            # Rebuild in-memory sheets from result
            sheets = rebuild_sheets_meta(result_sheets)
            for name, data in sheets.items():
                r, c = data["schema"]["shape"]
                print(f"     '{name}':  {r:,} rows × {c} cols")
            print("     Done.")
            write_audit_log(log_path, step_num, instruction, code, True)
            completed        += 1
            last_op_was_file  = False
            data_ops_ran      = True

    return sheets, completed, had_file_ops, last_op_was_file


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main() -> None:
    _banner(f"EXCEL AI  —  {BACKEND.upper()} backend")

    print("\nOpening file picker...")
    filepath = pick_file()
    if not filepath:
        print("  No file selected.")
        return
    print(f"  Selected: {filepath}")

    _cleanup_old_files(filepath)

    size_action = _check_file_size(filepath)
    if size_action is False:
        print("  Cancelled.")
        return

    log_path = _log_path(filepath)
    _log_session_start(log_path, filepath)
    print(f"  Audit log: {log_path}")

    print("\nReading file...")
    t0 = time.time()
    try:
        sheets = parse_file(filepath)
    except ValueError as exc:
        print(f"\n  ❌  {exc}")
        return
    except Exception as exc:
        print(f"  Failed to read file: {exc}")
        return

    if size_action == "truncate":
        for name in sheets:
            df = sheets[name]["dataframe"]
            if len(df) > 10_000:
                sheets[name]["dataframe"] = df.head(10_000).reset_index(drop=True)
                print(f"  Sheet '{name}' truncated to 10,000 rows.")

    print(f"  Parsed in {time.time() - t0:.1f}s")
    print_sheet_summary(sheets)
    print(f"\n  Sheet names: {list(sheets.keys())}")

    run_diagnostic_report(filepath, sheets)

    current_path:    str  = filepath
    had_formatting:  bool = False
    queued:          list = []
    step:            int  = 1
    total_completed: int  = 0

    print(
        "  Commands:\n"
        "    save / s  →  execute queued steps, save new version, continue\n"
        "    undo      →  remove last queued step (or roll back last saved version)\n"
        "    warn      →  reprint the health report\n"
        "    sheets    →  list all current sheet names and shapes\n"
        "    exit / q  →  execute remaining steps, save, and quit\n"
    )

    while True:
        print(f"\n{'─' * 62}")
        print_sheet_summary(sheets)
        pending_str = f"  [{len(queued)} pending]" if queued else ""
        print(f"\n  Step {step}{pending_str}  —  Instruction (blank line to submit  |  save / undo / warn / sheets / exit):")
        lines = []
        while True:
            try:
                line = input("   " if lines else "-> ")
            except EOFError:
                break
            stripped = line.strip()
            if not lines and stripped.lower() in ("save", "s", "undo", "exit", "quit", "q", "warn", "sheets"):
                lines = [stripped]
                break
            if not stripped:
                if lines:
                    break
                continue
            lines.append(stripped)
        raw = " ".join(lines).strip()

        if not raw:
            continue
        cmd = raw.lower()

        # ── UNDO ──────────────────────────────────────────────────────────────
        if cmd == "undo":
            if queued:
                removed, _ = queued.pop()
                step -= 1
                print(f"  Removed last queued step: '{removed}'")
            else:
                restore_path, msg = undo_last_version(filepath)
                print(f"  {msg}")
                if restore_path and os.path.exists(restore_path):
                    print(f"  Reloading from: {restore_path}")
                    try:
                        sheets = parse_file(restore_path)
                        current_path = restore_path
                        print_sheet_summary(sheets)
                    except Exception as exc:
                        print(f"  Could not reload: {exc}")
            continue

        # ── WARN ──────────────────────────────────────────────────────────────
        if cmd == "warn":
            run_diagnostic_report(filepath, sheets)
            continue

        # ── SHEETS ────────────────────────────────────────────────────────────
        if cmd == "sheets":
            print(f"\n  Sheets in memory ({len(sheets)}):")
            print_sheet_summary(sheets)
            continue

        # ── SAVE ──────────────────────────────────────────────────────────────
        if cmd in ("save", "s"):
            if not queued:
                print("  Nothing queued to save.")
                continue

            output_path = get_next_version_path(filepath)
            _banner(f"SAVE  →  {os.path.basename(output_path)}")

            sheets, done, had_file_ops, last_op_was_file = execute_queued(
                queued, sheets, output_path, log_path, current_path,
                total_completed, prior_had_formatting=had_formatting,
            )
            total_completed += done
            queued.clear()

            if done > 0:
                try:
                    if not last_op_was_file:
                        save_output(
                            sheets, output_path,
                            source_path=current_path,
                            preserve_formatting=had_file_ops,
                        )
                    had_formatting = had_formatting or had_file_ops
                    current_path   = output_path

                    # Refresh sheets from disk after save — catches any new sheets
                    sheets = refresh_sheets_from_disk(current_path, sheets)

                    print(f"\n  ✅  Saved: {output_path}")
                    print(f"  Sheets now in memory: {list(sheets.keys())}")
                    write_audit_log(
                        log_path, 0, "[SAVE CHECKPOINT]", "",
                        True, version_saved=output_path,
                    )
                except PermissionError:
                    print("  Could not save — close the file in Excel first.")
            else:
                print("  No steps succeeded — file not saved.")

            print(f"\n  Continuing...  (current: {os.path.basename(current_path)})")
            continue

        # ── EXIT ──────────────────────────────────────────────────────────────
        if cmd in ("exit", "quit", "q"):
            break

        # ── NORMAL INSTRUCTION ────────────────────────────────────────────────
        raw = _column_guard(raw, sheets)

        print("\nGenerating code...")
        t1 = time.time()
        try:
            code = get_code_from_deepseek(sheets, raw, model_cfg=MODEL_CFG)
        except RuntimeError as rte:
            msg = str(rte)
            if "rate limit" in msg.lower():
                print(f"\n  [rate-limit] {rte}")
                print("  Wait ~60 s then try typing this instruction again.")
            else:
                print(f"\n  API error: {rte}")
                print("  Check: DEEPSEEK_API_KEY in config.py (or env var) is set and valid.")
                print("  Get a key at: https://platform.deepseek.com → API Keys")
            continue
        except Exception as exc:
            print(f"\n  Unexpected error: {exc}")
            continue

        elapsed = time.time() - t1
        code = sanitize_sheet_names(code, sheets)

        # Guard: auto-regenerate if AI wrote openpyxl for a data op
        op_type = detect_operation_type(raw)
        is_pure_data_op = op_type in ("data", "cleanse", "summary", "join")
        if is_pure_data_op and _code_uses_openpyxl(code):
            print(
                "\n  [warn] AI generated openpyxl code for a data op — "
                "regenerating with explicit pandas-only constraint..."
            )
            try:
                pandas_instruction = (
                    raw + " — IMPORTANT: use pandas and the sheets dict ONLY. "
                    "Do NOT use load_workbook, openpyxl, filepath, pd.read_excel, "
                    "or pd.ExcelWriter."
                )
                code = get_code_from_deepseek(sheets, pandas_instruction, model_cfg=MODEL_CFG)
                code = sanitize_sheet_names(code, sheets)
                if _code_uses_openpyxl(code):
                    print(
                        "  [warn] Regenerated code still uses openpyxl — "
                        "queuing anyway; auto-strip will handle it."
                    )
                else:
                    print("  [ok] Regenerated code uses pandas only.")
            except (Exception, RuntimeError) as regen_exc:
                print(f"  [warn] Regeneration failed ({regen_exc}) — using original code.")

        print(f"\n{'─' * 45}\n{code}\n{'─' * 45}")
        print(f"  Step {step} queued.  ({elapsed:.1f}s)")
        queued.append((raw, code))
        step += 1

    # ── Final execute + save ───────────────────────────────────────────────────
    if not queued and total_completed == 0:
        print("\n  No instructions given. Nothing to do.")
        print("=" * 62)
        return

    output_path      = get_next_version_path(filepath)
    last_op_was_file = False

    if queued:
        _banner(f"FINAL RUN  →  {os.path.basename(output_path)}")
        sheets, done, had_file_ops, last_op_was_file = execute_queued(
            queued, sheets, output_path, log_path, current_path,
            total_completed, prior_had_formatting=had_formatting,
        )
        total_completed += done
        had_formatting  = had_formatting or had_file_ops

    print("\nSaving final output...")
    t_save = time.time()
    try:
        if not last_op_was_file:
            save_output(
                sheets, output_path,
                source_path=current_path,
                preserve_formatting=had_formatting,
            )
        # Final disk refresh
        sheets = refresh_sheets_from_disk(output_path, sheets)
        print(f"  Saved in {time.time() - t_save:.1f}s  →  {output_path}")
        print(f"  Sheets: {list(sheets.keys())}")
        print(f"  Audit log  →  {log_path}")
        write_audit_log(log_path, 0, "[FINAL SAVE]", "", True, version_saved=output_path)
    except PermissionError:
        print("  Could not save — close the file in Excel and retry.")

    print_session_tokens()
    print(f"\n  {total_completed} step(s) applied.")
    print("=" * 62)


if __name__ == "__main__":
    main()