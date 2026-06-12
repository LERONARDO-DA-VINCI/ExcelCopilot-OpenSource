"""
excel_ai_addin.py  —  xlwings bridge for the Excel AI Chat Panel

Exposed macros (called from VBA buttons on the ribbon):

  open_in_ai()       — duplicate the active workbook into a safe AI copy
  chat_send()        — read message from B3, run AI (chat or action), append to history
  chat_clear()       — clear the conversation history panel on the Chat sheet
  show_chat_sheet()  — activate the Chat sheet (creates it if missing)

Two modes, auto-detected per message
─────────────────────────────────────
  ACTION  — instruction that modifies the workbook
            "filter invoices above 5 lakh"
            "add Financial Year column", "merge sheets on GSTIN"
            Triggers the full Resolver → Coder → Execute pipeline.

  Q&A     — plain question about the data or general accounting topic
            "how many rows have status Pending?"
            "explain what GST reconciliation means"
            "what's the largest invoice in Sheet2?"
            Does NOT modify the workbook — just answers in the chat panel.

Full setup instructions in ADDIN_GUIDE.md → Step 4 (Chat Panel variant).
"""

import os
import sys
import shutil
import textwrap
from datetime import datetime

import xlwings as xw

# ── Ensure sibling Python modules are on sys.path ─────────────────────────────
_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from file_parser import parse_file, rebuild_sheets_meta, refresh_sheets_from_disk
from deepseek_client import (
    get_code_from_deepseek,
    make_corrector,
    print_session_tokens,
)
from code_executor import execute_code
from main import (
    save_output,
    get_next_version_path,
    _build_full_context,
    sanitize_sheet_names,
    detect_operation_type,
    _code_uses_openpyxl,
    write_audit_log,
    _log_path,
    _log_session_start,
    needs_presave,
)
from config import MODEL_CFG

# ── DeepSeek API client (re-used for Q&A mode) ───────────────────────────────
from openai import OpenAI as _OpenAI

_CHAT_SHEET_NAME = "Excel AI Chat"
_INPUT_CELL      = "B3"       # user types here
_HISTORY_START   = 6          # first row of the message log

# Colours (openpyxl-compatible hex, no #)
_COLOUR_USER    = "D6EAF8"    # soft blue   — user bubble
_COLOUR_AI      = "EAFAF1"    # soft green  — AI answer
_COLOUR_ACTION  = "FEF9E7"    # pale amber  — action output
_COLOUR_ERROR   = "FDEDEC"    # pale red    — error
_COLOUR_HEADER  = "1F4E79"    # dark navy   — panel header


# ══════════════════════════════════════════════════════════════════════════════
#  SESSION STATE
# ══════════════════════════════════════════════════════════════════════════════

_STATE: dict = {
    "source_path":    None,
    "working_path":   None,
    "sheets":         None,
    "log_path":       None,
    "step":           1,
    "had_formatting": False,
    "history":        [],     # list of {"role": "user"|"assistant", "content": str}
    "next_row":       _HISTORY_START,  # next free row in the chat panel
}


# ══════════════════════════════════════════════════════════════════════════════
#  MACRO 1 — OPEN IN AI
# ══════════════════════════════════════════════════════════════════════════════

def open_in_ai():
    """
    Excel macro: duplicate the active workbook into a safe AI working copy
    and open the Chat panel sheet.

    VBA call:
        Sub OpenInAI()
            RunPython "import excel_ai_addin; excel_ai_addin.open_in_ai()"
        End Sub
    """
    app  = xw.apps.active
    book = app.books.active
    src  = book.fullname

    if not src or not os.path.exists(src):
        _alert(book, "Save the workbook first (Ctrl+S), then click Open in AI.")
        return

    base, ext = os.path.splitext(src)
    ext = ext.lower() if ext.lower() in (".xlsx", ".xlsm", ".xls") else ".xlsx"
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest  = f"{base}_AI_copy_{stamp}{ext}"

    try:
        shutil.copy2(src, dest)
    except Exception as exc:
        _alert(book, f"Could not create working copy: {exc}")
        return

    try:
        dup_book = app.books.open(dest)
        dup_book.activate()
    except Exception as exc:
        _alert(book, f"Could not open working copy: {exc}")
        return

    # Parse
    try:
        sheets = parse_file(dest)
    except Exception as exc:
        _alert(dup_book, f"Error loading file: {exc}")
        return

    log_path = _log_path(dest)
    _log_session_start(log_path, src)

    _STATE["source_path"]    = src
    _STATE["working_path"]   = dest
    _STATE["sheets"]         = sheets
    _STATE["log_path"]       = log_path
    _STATE["step"]           = 1
    _STATE["had_formatting"] = False
    _STATE["history"]        = []
    _STATE["next_row"]       = _HISTORY_START

    # Build (or refresh) the chat panel sheet
    _build_chat_sheet(dup_book, sheets)

    # Welcome message
    shape_lines = "\n".join(
        f"  • '{n}': {d['schema']['shape'][0]:,} rows × {d['schema']['shape'][1]} cols"
        for n, d in sheets.items()
    )
    welcome = (
        f"✅ Working copy ready.\n"
        f"Source: {os.path.basename(src)}\n"
        f"Sheets loaded:\n{shape_lines}\n\n"
        "You can ask questions about the data OR give instructions like\n"
        '  "filter rows where Amount > 5 lakh"\n'
        '  "what is the total GST in Sheet2?"\n'
        '  "add a Financial Year column based on Date"\n'
    )
    _append_message(dup_book, "assistant", welcome, _COLOUR_AI)


# ══════════════════════════════════════════════════════════════════════════════
#  MACRO 2 — CHAT SEND
# ══════════════════════════════════════════════════════════════════════════════

def chat_send():
    """
    Excel macro: read the message typed in B3 of the Chat sheet, classify it
    as a Q&A or an ACTION, run the appropriate pipeline, and append the
    result to the conversation history.

    VBA call:
        Sub ChatSend()
            RunPython "import excel_ai_addin; excel_ai_addin.chat_send()"
        End Sub
    """
    app  = xw.apps.active
    book = app.books.active

    if _STATE["working_path"] is None or _STATE["sheets"] is None:
        _alert(book, "Click 'Open in AI' first.")
        return

    chat_ws = _get_or_create_chat_sheet(book)
    message = str(chat_ws.range(_INPUT_CELL).value or "").strip()

    if not message:
        chat_ws.range(_INPUT_CELL).value = "← Type your message here, then click Send"
        return

    # Clear the input cell
    chat_ws.range(_INPUT_CELL).value = ""

    # Echo the user message
    _append_message(book, "user", message, _COLOUR_USER)
    _STATE["history"].append({"role": "user", "content": message})

    # Classify
    mode = _classify_message(message, _STATE["sheets"])

    if mode == "qa":
        _handle_qa(book, message)
    else:
        _handle_action(book, message)


# ══════════════════════════════════════════════════════════════════════════════
#  MACRO 3 — CLEAR CHAT
# ══════════════════════════════════════════════════════════════════════════════

def chat_clear():
    """
    Excel macro: wipe the conversation history panel (but keep the input UI).

    VBA call:
        Sub ChatClear()
            RunPython "import excel_ai_addin; excel_ai_addin.chat_clear()"
        End Sub
    """
    app  = xw.apps.active
    book = app.books.active
    chat_ws = _get_or_create_chat_sheet(book)

    last_row = chat_ws.cells.last_cell.row
    if last_row >= _HISTORY_START:
        chat_ws.range(f"A{_HISTORY_START}:D{last_row}").clear()

    _STATE["history"]  = []
    _STATE["next_row"] = _HISTORY_START

    _append_message(book, "assistant",
                    "Chat cleared. Ready for new instructions.", _COLOUR_AI)


# ══════════════════════════════════════════════════════════════════════════════
#  MACRO 4 — SHOW CHAT SHEET
# ══════════════════════════════════════════════════════════════════════════════

def show_chat_sheet():
    """
    Excel macro: jump to the Excel AI Chat sheet (creates it if missing).

    VBA call:
        Sub ShowChatSheet()
            RunPython "import excel_ai_addin; excel_ai_addin.show_chat_sheet()"
        End Sub
    """
    app  = xw.apps.active
    book = app.books.active
    chat_ws = _get_or_create_chat_sheet(book)
    chat_ws.activate()


# ══════════════════════════════════════════════════════════════════════════════
#  Q&A HANDLER  (no workbook modification)
# ══════════════════════════════════════════════════════════════════════════════

def _handle_qa(book: xw.Book, message: str) -> None:
    """Answer a question about the data using DeepSeek; never modifies the workbook."""
    sheets = _STATE["sheets"]

    # Build a compact data summary for the LLM
    context = _build_full_context(sheets)

    # Construct a conversation with history (last 10 turns for context window)
    history_tail = _STATE["history"][-10:]  # keep context manageable

    system_prompt = textwrap.dedent(f"""
        You are Excel AI, an expert assistant for Indian CA and accounting workflows.
        You are answering questions about a spreadsheet the user has open.

        SPREADSHEET SUMMARY:
        {context}

        Rules:
        - Answer concisely and accurately based on the data summary above.
        - If a calculation is needed (sum, count, average), show the formula and result.
        - Use Indian number formatting (lakh / crore) where appropriate.
        - If you cannot determine the answer from the summary, say so honestly.
        - Do NOT generate Python code in Q&A mode.
        - Do NOT suggest modifying the workbook unless explicitly asked.
    """).strip()

    messages_payload = []
    for turn in history_tail:
        messages_payload.append(turn)

    # If the last message in history is already the user message, don't double-add
    if not messages_payload or messages_payload[-1]["content"] != message:
        messages_payload.append({"role": "user", "content": message})

    try:
        api_key = MODEL_CFG.get("api_key") or os.getenv("DEEPSEEK_API_KEY", "")
        client  = _OpenAI(
            api_key  = api_key,
            base_url = "https://api.deepseek.com",
        )
        response = client.chat.completions.create(
            model    = MODEL_CFG.get("model", "deepseek-chat"),
            messages = [{"role": "system", "content": system_prompt}] + messages_payload,
            max_tokens = 1024,
            temperature = 0.2,
        )
        answer = response.choices[0].message.content.strip()
    except Exception as exc:
        answer = f"⚠ Could not reach AI: {exc}\nCheck your DEEPSEEK_API_KEY in config.py."

    _STATE["history"].append({"role": "assistant", "content": answer})
    _append_message(book, "assistant", answer, _COLOUR_AI)


# ══════════════════════════════════════════════════════════════════════════════
#  ACTION HANDLER  (modifies the workbook)
# ══════════════════════════════════════════════════════════════════════════════

def _handle_action(book: xw.Book, instruction: str) -> None:
    """Run the full Resolver → Coder → Execute pipeline and save a new version."""
    sheets       = _STATE["sheets"]
    working_path = _STATE["working_path"]
    log_path     = _STATE["log_path"]
    step_num     = _STATE["step"]

    _append_message(book, "assistant",
                    f"⚙ Running step {step_num}: {instruction[:80]}…", _COLOUR_ACTION)

    # Stage 1+2: Resolver → Coder
    try:
        code = get_code_from_deepseek(sheets, instruction, model_cfg=MODEL_CFG)
    except Exception as exc:
        msg = f"❌ AI error (step {step_num}): {exc}"
        _STATE["history"].append({"role": "assistant", "content": msg})
        _append_message(book, "assistant", msg, _COLOUR_ERROR)
        write_audit_log(log_path, step_num, instruction, "", False, error=str(exc))
        return

    code = sanitize_sheet_names(code, sheets)

    # Guard: auto-regenerate if data op was given openpyxl code
    op_type      = detect_operation_type(instruction)
    is_pure_data = op_type in ("data", "cleanse", "summary", "join")
    if is_pure_data and _code_uses_openpyxl(code):
        try:
            pandas_instruction = (
                instruction
                + " — use pandas and the sheets dict ONLY. "
                  "Do NOT use load_workbook, openpyxl, filepath, "
                  "pd.read_excel, or pd.ExcelWriter."
            )
            code = get_code_from_deepseek(sheets, pandas_instruction, model_cfg=MODEL_CFG)
            code = sanitize_sheet_names(code, sheets)
        except Exception:
            pass

    # Stage 3: Execute with self-corrector
    corrector = make_corrector(instruction, _build_full_context(sheets), MODEL_CFG)
    result_sheets, error = execute_code(
        sheets, code, working_path, corrector=corrector
    )

    if error:
        short_error = error[:400]
        msg = f"❌ Step {step_num} failed:\n{short_error}"
        _STATE["history"].append({"role": "assistant", "content": msg})
        _append_message(book, "assistant", msg, _COLOUR_ERROR)
        write_audit_log(log_path, step_num, instruction, code, False, error=error)
        return

    # Rebuild, save, refresh
    sheets      = rebuild_sheets_meta(result_sheets)
    output_path = get_next_version_path(working_path)

    try:
        save_output(
            sheets,
            output_path,
            source_path=working_path,
            preserve_formatting=_STATE["had_formatting"],
        )
    except PermissionError:
        msg = (
            f"⚠ Cannot save — close the output file in Excel first:\n"
            f"{os.path.basename(output_path)}"
        )
        _append_message(book, "assistant", msg, _COLOUR_ERROR)
        return

    sheets = refresh_sheets_from_disk(output_path, sheets)

    _STATE["sheets"]       = sheets
    _STATE["working_path"] = output_path
    _STATE["step"]         += 1

    write_audit_log(log_path, step_num, instruction, code, True,
                    version_saved=output_path)

    # Open the new version in Excel
    try:
        new_book = xw.apps.active.books.open(output_path)
        new_book.activate()
        book = new_book   # update reference for message append
    except Exception:
        pass  # file was saved — non-fatal

    sheet_summary = "\n".join(
        f"  • '{n}': {d['schema']['shape'][0]:,} rows × {d['schema']['shape'][1]} cols"
        for n, d in sheets.items()
    )
    result_msg = (
        f"✅ Step {step_num} done.\n"
        f"Saved: {os.path.basename(output_path)}\n\n"
        f"Sheets:\n{sheet_summary}"
    )
    _STATE["history"].append({"role": "assistant", "content": result_msg})
    _append_message(book, "assistant", result_msg, _COLOUR_ACTION)


# ══════════════════════════════════════════════════════════════════════════════
#  MESSAGE CLASSIFICATION
# ══════════════════════════════════════════════════════════════════════════════

_ACTION_VERBS = {
    "filter", "add", "create", "remove", "delete", "merge", "split", "sort",
    "highlight", "color", "colour", "bold", "format", "rename", "move",
    "calculate", "insert", "update", "replace", "clean", "deduplicate",
    "pivot", "chart", "plot", "graph", "apply", "set", "change",
    "summarise", "summarize", "aggregate", "group", "join", "drop",
    "fill", "convert", "transform", "extract",
}


def _classify_message(message: str, sheets: dict) -> str:
    """
    Returns 'action' or 'qa'.

    Heuristic: a message starting with (or containing) an action verb that
    implies a workbook change is classified as 'action'; questions and
    data-lookup requests are 'qa'.
    """
    lower = message.lower().strip()

    # Explicit question signals
    if any(lower.startswith(q) for q in (
        "what", "how", "why", "which", "who", "where", "when",
        "can you explain", "explain", "tell me", "show me the",
        "list", "count", "how many", "what is", "what are",
        "is there", "does", "do we have", "check",
    )):
        return "qa"

    # Question mark anywhere → qa
    if "?" in message:
        return "qa"

    # First word is an action verb → action
    first_word = lower.split()[0] if lower.split() else ""
    if first_word in _ACTION_VERBS:
        return "action"

    # Any strong action verb present → action
    words = set(lower.split())
    if words & _ACTION_VERBS:
        return "action"

    # Default: treat as Q&A (safer — only modifies when confident)
    return "qa"


# ══════════════════════════════════════════════════════════════════════════════
#  CHAT PANEL SHEET BUILDER
# ══════════════════════════════════════════════════════════════════════════════

def _build_chat_sheet(book: xw.Book, sheets: dict) -> xw.Sheet:
    """Create (or reset) the chat panel sheet and set up its layout."""
    from openpyxl.utils import get_column_letter   # noqa: local import — xlwings context

    # Delete existing chat sheet so we start fresh
    if _CHAT_SHEET_NAME in [ws.name for ws in book.sheets]:
        book.sheets[_CHAT_SHEET_NAME].delete()

    ws = book.sheets.add(_CHAT_SHEET_NAME, after=book.sheets[-1])
    ws.activate()

    # ── Column widths ─────────────────────────────────────────────────────────
    ws.range("A:A").column_width = 12   # Role badge
    ws.range("B:B").column_width = 70   # Message body
    ws.range("C:C").column_width = 20   # Timestamp
    ws.range("D:D").column_width = 3    # Spacer

    # ── Row heights ───────────────────────────────────────────────────────────
    ws.range("1:1").row_height = 36    # Title bar
    ws.range("2:2").row_height = 6     # Spacer
    ws.range("3:3").row_height = 30    # Input row
    ws.range("4:4").row_height = 6     # Spacer
    ws.range("5:5").row_height = 20    # Divider / column header

    # ── Title bar (row 1) ─────────────────────────────────────────────────────
    title_cell = ws.range("A1")
    title_cell.value = "  💬  Excel AI Chat"
    ws.range("A1:C1").merge()
    _style_cell(title_cell, bg=_COLOUR_HEADER, fg="FFFFFF",
                bold=True, font_size=14, wrap=False)

    # ── Input row (row 3) ─────────────────────────────────────────────────────
    label_cell = ws.range("A3")
    label_cell.value = "  Message:"
    _style_cell(label_cell, bg="EBF5FB", fg="1A5276", bold=True, wrap=False)

    input_cell = ws.range(_INPUT_CELL)
    input_cell.value = ""
    _style_cell(input_cell, bg="FDFEFE", fg="17202A", bold=False,
                border=True, wrap=True)

    hint_cell = ws.range("C3")
    hint_cell.value = "← Type here, then click Send"
    _style_cell(hint_cell, bg="FDFEFE", fg="AAB7B8", bold=False,
                italic=True, font_size=9, wrap=False)

    # ── Divider / column header (row 5) ──────────────────────────────────────
    ws.range("A5").value = "From"
    ws.range("B5").value = "Message"
    ws.range("C5").value = "Time"
    for col in ("A5", "B5", "C5"):
        _style_cell(ws.range(col), bg="AED6F1", fg="1A5276",
                    bold=True, wrap=False)

    _STATE["next_row"] = _HISTORY_START
    return ws


def _get_or_create_chat_sheet(book: xw.Book) -> xw.Sheet:
    """Return the chat sheet, creating it if it was deleted."""
    if _CHAT_SHEET_NAME not in [ws.name for ws in book.sheets]:
        return _build_chat_sheet(book, _STATE.get("sheets") or {})
    return book.sheets[_CHAT_SHEET_NAME]


def _append_message(book: xw.Book, role: str, content: str, colour: str) -> None:
    """Write one message bubble to the chat panel."""
    try:
        ws  = _get_or_create_chat_sheet(book)
        row = _STATE["next_row"]

        # Role badge
        badge = "You" if role == "user" else "AI"
        role_cell = ws.range(f"A{row}")
        role_cell.value = f"  {badge}"
        _style_cell(role_cell, bg=colour, fg="17202A",
                    bold=(role == "user"), wrap=False)

        # Message body — auto-wrap
        msg_cell = ws.range(f"B{row}")
        msg_cell.value = content
        _style_cell(msg_cell, bg=colour, fg="17202A",
                    bold=False, wrap=True)

        # Timestamp
        ts_cell = ws.range(f"C{row}")
        ts_cell.value = datetime.now().strftime("%H:%M:%S")
        _style_cell(ts_cell, bg=colour, fg="7F8C8D",
                    bold=False, font_size=9, wrap=False)

        # Adjust row height for wrapped content
        line_count = max(1, content.count("\n") + 1)
        estimated_height = max(30, min(line_count * 18, 200))
        ws.range(f"{row}:{row}").row_height = estimated_height

        # Blank spacer row
        spacer_row = row + 1
        ws.range(f"A{spacer_row}:D{spacer_row}").row_height = 4

        _STATE["next_row"] = row + 2

        # Scroll to the latest message
        try:
            ws.activate()
            ws.range(f"B{row}").select()
        except Exception:
            pass

    except Exception as exc:
        # Non-fatal — don't crash the whole macro over a display error
        print(f"[excel_ai_addin] _append_message failed: {exc}")


def _style_cell(
    cell,
    bg:        str  = "FFFFFF",
    fg:        str  = "000000",
    bold:      bool = False,
    italic:    bool = False,
    font_size: int  = 11,
    wrap:      bool = True,
    border:    bool = False,
) -> None:
    """Apply fill, font, and alignment to an xlwings range via the API object."""
    try:
        api = cell.api   # win32com / appscript handle

        # Background
        api.Interior.Color = _hex_to_rgb(bg)

        # Font
        api.Font.Color = _hex_to_rgb(fg)
        api.Font.Bold  = bold
        api.Font.Italic = italic
        api.Font.Size  = font_size

        # Alignment
        api.WrapText   = wrap
        api.VerticalAlignment = -4160   # xlVAlignTop

        if border:
            for edge in range(7, 13):   # xlEdgeLeft … xlInsideHorizontal
                try:
                    api.Borders(edge).LineStyle = 1   # xlContinuous
                    api.Borders(edge).Weight    = 2   # xlThin
                    api.Borders(edge).Color     = _hex_to_rgb("BFC9CA")
                except Exception:
                    pass
    except Exception:
        pass   # macOS appscript may not support all properties


def _hex_to_rgb(hex_colour: str) -> int:
    """Convert a 6-char hex string (no #) to a Windows COLORREF int (BGR)."""
    hex_colour = hex_colour.lstrip("#")
    r = int(hex_colour[0:2], 16)
    g = int(hex_colour[2:4], 16)
    b = int(hex_colour[4:6], 16)
    return r + (g << 8) + (b << 16)   # Windows BGR format


def _alert(book: xw.Book, message: str) -> None:
    """Best-effort alert — writes to B3 of the chat sheet or falls back silently."""
    try:
        _get_or_create_chat_sheet(book).range(_INPUT_CELL).value = f"⚠ {message}"
    except Exception:
        pass


# ── Entry point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("This module is called from Excel via xlwings.")
    print("See ADDIN_GUIDE.md → 'Chat Panel Setup' for full instructions.")