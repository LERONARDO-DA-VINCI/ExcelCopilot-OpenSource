"""
server.py  —  Excel AI Task Pane Backend Server

Runs a local Flask server on port 5005.
The Office JS task pane (taskpane/taskpane.html) talks to this server.
xlwings is no longer needed — this replaces the sheet-based chat entirely.

Start with:
    python server.py

Then in Excel:
    - Click Excel AI → Open Chat Panel  (via the xlwings macro or button)
    - Or open taskpane/taskpane.html directly via the add-in manifest

Architecture:
    Office JS Task Pane (HTML)
        ↕  HTTP fetch to localhost:5005
    server.py  (Flask)
        ↕  imports
    main.py / deepseek_client.py / code_executor.py / file_parser.py
"""

import os
import sys
import json
import shutil
import threading
import traceback
from datetime import datetime
from pathlib import Path

from flask import Flask, request, jsonify
from flask_cors import CORS

# ── Ensure sibling modules are importable ─────────────────────────────────────
_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from file_parser import parse_file, rebuild_sheets_meta, refresh_sheets_from_disk
from deepseek_client import get_code_from_deepseek, make_corrector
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

from openai import OpenAI as _OpenAI

# ── Flask app ─────────────────────────────────────────────────────────────────
app = Flask(__name__, static_folder="taskpane", static_url_path="/taskpane")
CORS(app)  # allow Excel JS origin

# ── Session state (one session at a time — fine for solo use) ─────────────────
_STATE: dict = {
    "source_path":    None,
    "working_path":   None,
    "sheets":         None,
    "log_path":       None,
    "step":           1,
    "had_formatting": False,
    "history":        [],
}
_LOCK = threading.Lock()


# ══════════════════════════════════════════════════════════════════════════════
#  ROUTES
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/ping")
def ping():
    return jsonify({"ok": True, "version": "2.0"})


@app.route("/open", methods=["POST"])
def open_file():
    """
    POST /open   { "path": "C:\\Users\\...\\invoices.xlsx" }
    Duplicates the file into a safe AI copy and parses it.
    Returns a welcome message with sheet info.
    """
    data = request.get_json(silent=True) or {}
    src  = (data.get("path") or "").strip()

    if not src or not os.path.exists(src):
        return jsonify({"error": "File not found. Save the workbook first (Ctrl+S)."}), 400

    base, ext = os.path.splitext(src)
    ext   = ext.lower() if ext.lower() in (".xlsx", ".xlsm", ".xls") else ".xlsx"
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest  = f"{base}_AI_{stamp}{ext}"

    try:
        shutil.copy2(src, dest)
    except Exception as exc:
        return jsonify({"error": f"Could not create working copy: {exc}"}), 500

    try:
        sheets = parse_file(dest)
    except Exception as exc:
        return jsonify({"error": f"Error reading file: {exc}"}), 500

    log_path = _log_path(dest)
    _log_session_start(log_path, src)

    with _LOCK:
        _STATE["source_path"]    = src
        _STATE["working_path"]   = dest
        _STATE["sheets"]         = sheets
        _STATE["log_path"]       = log_path
        _STATE["step"]           = 1
        _STATE["had_formatting"] = False
        _STATE["history"]        = []

    shape_lines = "\n".join(
        f"  • '{n}': {d['schema']['shape'][0]:,} rows × {d['schema']['shape'][1]} cols"
        for n, d in sheets.items()
    )
    welcome = (
        f"✅ Working copy ready.\n"
        f"Source: {os.path.basename(src)}\n"
        f"Sheets loaded:\n{shape_lines}\n\n"
        'Type instructions like "filter rows where Amount > 5 lakh" '
        'or questions like "how many rows have Status = Pending?"'
    )
    return jsonify({"message": welcome, "working_path": dest})


@app.route("/chat", methods=["POST"])
def chat():
    """
    POST /chat   { "message": "filter rows where ..." }
    Classifies the message and routes to Q&A or action pipeline.
    Returns { "message": "...", "type": "qa|action|error" }
    """
    data    = request.get_json(silent=True) or {}
    message = (data.get("message") or "").strip()

    if not message:
        return jsonify({"error": "Empty message"}), 400

    with _LOCK:
        if _STATE["sheets"] is None:
            return jsonify({
                "message": "⚠ Please open a file first using the 'Open File' button.",
                "type": "error"
            })

        # Add to history
        _STATE["history"].append({"role": "user", "content": message})

        mode = _classify_message(message)

        if mode == "qa":
            reply = _handle_qa(message)
            msg_type = "qa"
        else:
            reply = _handle_action(message)
            msg_type = "action"

        _STATE["history"].append({"role": "assistant", "content": reply})

    return jsonify({"message": reply, "type": msg_type})


@app.route("/status")
def status():
    """Return current session state for the UI."""
    with _LOCK:
        return jsonify({
            "active":        _STATE["sheets"] is not None,
            "source":        os.path.basename(_STATE["source_path"]) if _STATE["source_path"] else None,
            "working_path":  _STATE["working_path"],
            "step":          _STATE["step"],
            "sheet_names":   list(_STATE["sheets"].keys()) if _STATE["sheets"] else [],
        })


@app.route("/clear", methods=["POST"])
def clear_history():
    with _LOCK:
        _STATE["history"] = []
    return jsonify({"ok": True})


# ══════════════════════════════════════════════════════════════════════════════
#  Q&A HANDLER
# ══════════════════════════════════════════════════════════════════════════════

def _handle_qa(message: str) -> str:
    sheets  = _STATE["sheets"]
    context = _build_full_context(sheets)
    history = _STATE["history"][-10:]

    system_prompt = (
        "You are Excel AI, an expert assistant for Indian CA and accounting workflows.\n"
        "You are answering questions about a spreadsheet the user has open.\n\n"
        f"SPREADSHEET SUMMARY:\n{context}\n\n"
        "Rules:\n"
        "- Answer concisely and accurately based on the data summary above.\n"
        "- If a calculation is needed (sum, count, average), show the formula and result.\n"
        "- Use Indian number formatting (lakh / crore) where appropriate.\n"
        "- If you cannot determine the answer from the summary, say so honestly.\n"
        "- Do NOT generate Python code. Do NOT suggest modifying the workbook."
    )

    messages_payload = [m for m in history if m["content"] != message]
    messages_payload.append({"role": "user", "content": message})

    try:
        api_key = MODEL_CFG.get("api_key") or os.getenv("DEEPSEEK_API_KEY", "")
        if not api_key:
            return "⚠ DEEPSEEK_API_KEY not set. Set it in your environment or config.py."
        client = _OpenAI(api_key=api_key, base_url="https://api.deepseek.com")
        resp   = client.chat.completions.create(
            model       = MODEL_CFG.get("model", "deepseek-chat"),
            messages    = [{"role": "system", "content": system_prompt}] + messages_payload,
            max_tokens  = 1024,
            temperature = 0.2,
        )
        return resp.choices[0].message.content.strip()
    except Exception as exc:
        return f"⚠ AI error: {exc}"


# ══════════════════════════════════════════════════════════════════════════════
#  ACTION HANDLER
# ══════════════════════════════════════════════════════════════════════════════

def _handle_action(instruction: str) -> str:
    sheets       = _STATE["sheets"]
    working_path = _STATE["working_path"]
    log_path     = _STATE["log_path"]
    step_num     = _STATE["step"]

    # Stage 1+2: Resolver → Coder
    try:
        code = get_code_from_deepseek(sheets, instruction, model_cfg=MODEL_CFG)
    except Exception as exc:
        write_audit_log(log_path, step_num, instruction, "", False, error=str(exc))
        return f"❌ AI error (step {step_num}): {exc}"

    code = sanitize_sheet_names(code, sheets)

    # Guard: re-generate if data op got openpyxl code
    op_type      = detect_operation_type(instruction)
    is_pure_data = op_type in ("data", "cleanse", "summary", "join")
    if is_pure_data and _code_uses_openpyxl(code):
        try:
            code = get_code_from_deepseek(
                sheets,
                instruction + " — use pandas ONLY. No load_workbook.",
                model_cfg=MODEL_CFG,
            )
            code = sanitize_sheet_names(code, sheets)
        except Exception:
            pass

    # Stage 3: Execute with self-corrector
    corrector = make_corrector(instruction, _build_full_context(sheets), MODEL_CFG)
    result_sheets, error = execute_code(sheets, code, working_path, corrector=corrector)

    if error:
        write_audit_log(log_path, step_num, instruction, code, False, error=error)
        return f"❌ Step {step_num} failed:\n{error[:400]}"

    # Rebuild and save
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
        return (
            f"⚠ Cannot save — close the output file in Excel first:\n"
            f"{os.path.basename(output_path)}"
        )

    sheets = refresh_sheets_from_disk(output_path, sheets)

    _STATE["sheets"]       = sheets
    _STATE["working_path"] = output_path
    _STATE["step"]         += 1

    write_audit_log(log_path, step_num, instruction, code, True, version_saved=output_path)

    sheet_summary = "\n".join(
        f"  • '{n}': {d['schema']['shape'][0]:,} rows × {d['schema']['shape'][1]} cols"
        for n, d in sheets.items()
    )
    return (
        f"✅ Step {step_num} done.\n"
        f"Saved: {os.path.basename(output_path)}\n\n"
        f"Sheets now:\n{sheet_summary}"
    )


# ══════════════════════════════════════════════════════════════════════════════
#  MESSAGE CLASSIFIER
# ══════════════════════════════════════════════════════════════════════════════

_ACTION_VERBS = {
    "filter", "add", "create", "remove", "delete", "merge", "split", "sort",
    "highlight", "color", "colour", "bold", "format", "rename", "move",
    "calculate", "insert", "update", "replace", "clean", "deduplicate",
    "pivot", "chart", "plot", "graph", "apply", "set", "change",
    "summarise", "summarize", "aggregate", "group", "join", "drop",
    "fill", "convert", "transform", "extract",
}

def _classify_message(message: str) -> str:
    lower = message.lower().strip()
    if any(lower.startswith(q) for q in (
        "what", "how", "why", "which", "who", "where", "when",
        "can you explain", "explain", "tell me", "show me the",
        "list", "count", "how many", "what is", "what are",
        "is there", "does", "do we have", "check",
    )):
        return "qa"
    if "?" in message:
        return "qa"
    words = set(lower.split())
    if words & _ACTION_VERBS:
        return "action"
    return "qa"


# ══════════════════════════════════════════════════════════════════════════════
#  ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    print("=" * 60)
    print("  Excel AI Task Pane Server")
    print("  Running on  http://localhost:5005")
    print("  Task pane:  http://localhost:5005/taskpane/taskpane.html")
    print("=" * 60)
    app.run(host="127.0.0.1", port=5005, debug=False, threaded=True)