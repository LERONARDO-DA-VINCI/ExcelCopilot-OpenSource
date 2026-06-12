# Excel AI — Chat Panel Add-in Guide

How to embed Excel AI inside Excel as a **Copilot-style chat panel** — a dedicated
sheet that stays inside the workbook, with a typed input box and a scrolling
conversation history, powered by DeepSeek AI.

---

## What you get

```
┌──────────────────────────────────────────────────────────────────┐
│  Excel AI Chat                                           [ribbon] │
├──────────────────────────────────────────────────────────────────┤
│  Message:  [____________________________]  ← Type here, then Send│
├──────────────────────────────────────────────────────────────────┤
│  From   │  Message                                  │  Time      │
│─────────┼────────────────────────────────────────────┼───────────│
│  You    │  how many rows have Status = Pending?      │  10:14:02  │
│  AI     │  Sheet1 has 37 rows with Status = Pending. │  10:14:05  │
│  You    │  filter those rows and save                │  10:15:11  │
│  AI     │  ✅ Step 1 done. Saved: invoices_v1.xlsx   │  10:15:18  │
│  You    │  add a Financial Year column based on Date │  10:16:03  │
│  AI     │  ✅ Step 2 done. Saved: invoices_v2.xlsx   │  10:16:09  │
└──────────────────────────────────────────────────────────────────┘
```

**Two modes, auto-detected per message:**

| Mode   | What triggers it | What happens |
|--------|------------------|--------------|
| **Q&A**    | Questions ("how many…", "what is…", "explain…", "?") | AI answers using the spreadsheet data — workbook is NOT modified |
| **Action** | Instructions ("filter", "add", "merge", "create", "sort"…) | Full AI → code → execute pipeline; saves a new versioned `.xlsx` |

The chat history persists across steps in a session so the AI has context.

---

## Prerequisites

| Requirement | Notes |
|-------------|-------|
| Windows 10/11 with Excel 365 or Excel 2019+ | xlwings works on macOS too — see note at bottom |
| Python 3.11+ | `python --version` to check |
| DeepSeek API key | [platform.deepseek.com](https://platform.deepseek.com) → API Keys (free tier works) |

---

## Step 1 — Install Python dependencies

```bash
pip install xlwings openai pandas openpyxl xlsxwriter
```

Then install the xlwings COM add-in (once per machine):

```bash
xlwings addin install
```

Restart Excel after running this. You will see an **xlwings** tab appear in the ribbon.

---

## Step 2 — Set your DeepSeek API key

**Recommended (key stays out of source code):**

```powershell
# Windows PowerShell — paste into your profile or run before each session
$env:DEEPSEEK_API_KEY = "sk-your-key-here"
```

```bash
# macOS / Linux
export DEEPSEEK_API_KEY="sk-your-key-here"
```

Or open `config.py` and paste the key on the `DEEPSEEK_API_KEY` line (not recommended
for shared machines).

---

## Step 3 — Place all files in one folder

Your project folder should look like this:

```
excel_ai/
├── excel_ai_addin.py     ← the rewritten chat-panel bridge (this repo)
├── excel_ai_addin.xlsm   ← the Excel file you'll save as .xlam
├── main.py
├── deepseek_client.py
├── code_executor.py
├── file_parser.py
├── config.py
└── requirements.txt
```

> **Important:** `excel_ai_addin.py` must live in the *same folder* as
> `main.py`, `config.py`, etc. The bridge imports them at runtime.

---

## Step 4 — Add the four VBA macros

Open `excel_ai_addin.xlsm` in Excel, then:

1. Press **Alt + F11** to open the VBA Editor.
2. In the left pane, find **Module1** under `VBAProject (excel_ai_addin.xlsm)`.
3. **Replace** the entire contents of Module1 with:

```vba
' ═══════════════════════════════════════════════════════
'  Excel AI Chat Panel — VBA bridge
'  Each Sub simply hands control to Python via xlwings.
' ═══════════════════════════════════════════════════════

Sub OpenInAI()
    ' Creates an AI working copy of the active workbook
    ' and opens the chat panel sheet inside it.
    RunPython "import excel_ai_addin; excel_ai_addin.open_in_ai()"
End Sub

Sub ChatSend()
    ' Reads the message typed in cell B3 of the Chat sheet,
    ' runs Q&A or action pipeline, and appends the reply.
    RunPython "import excel_ai_addin; excel_ai_addin.chat_send()"
End Sub

Sub ChatClear()
    ' Wipes the conversation history panel.
    RunPython "import excel_ai_addin; excel_ai_addin.chat_clear()"
End Sub

Sub ShowChatSheet()
    ' Jumps to the chat panel sheet (creates it if missing).
    RunPython "import excel_ai_addin; excel_ai_addin.show_chat_sheet()"
End Sub
```

4. Press **Ctrl + S** to save.
5. Close the VBA Editor.

---

## Step 5 — Add ribbon buttons

You want four buttons in the ribbon, like Copilot's sidebar controls.

1. Right-click the ribbon → **Customize the Ribbon**.
2. Click **New Tab** → rename it **Excel AI**.
3. Inside that tab, click **New Group** → rename it **Chat**.
4. In the left panel, change the dropdown to **Macros**.
5. Add each macro as a button:

| Macro name | Suggested button name | Suggested icon |
|------------|----------------------|----------------|
| `OpenInAI` | Open in AI | FolderOpen |
| `ChatSend` | Send | CheckMark |
| `ChatClear` | Clear Chat | Undo |
| `ShowChatSheet` | Show Chat | Comment |

6. Click **OK**.

You now have an **Excel AI** tab in the ribbon with four buttons.

---

## Step 6 — Save as an Excel Add-in (.xlam)

1. In Excel: **File → Save As → Browse**.
2. Change *Save as type* to **Excel Add-in (*.xlam)**.
3. Save to:

```
C:\Users\YourName\AppData\Roaming\Microsoft\AddIns\ExcelAI.xlam
```

4. Close the file. Now load it:
   - **File → Options → Add-ins → Manage: Excel Add-ins → Go…**
   - Click **Browse** → navigate to `ExcelAI.xlam` → click OK → tick its checkbox → OK.

The **Excel AI** ribbon tab now appears every time you open Excel.

---

## Step 7 — Point xlwings to your Python folder

When you save as `.xlam`, xlwings needs to know where `excel_ai_addin.py` lives.

1. Click the **xlwings** ribbon tab → **xlwings Settings**.
2. Set **Interpreter** to the full path of your Python executable, e.g.:

```
C:\Users\YourName\AppData\Local\Programs\Python\Python311\python.exe
```

3. Set **PYTHONPATH** to the folder that contains `excel_ai_addin.py`, e.g.:

```
C:\Users\YourName\Documents\excel_ai
```

4. Click OK.

---

## Using the chat panel

### Typical workflow

1. Open any `.xlsx`, `.xls`, or `.xlsm` file.
2. Click **Excel AI → Open in AI** in the ribbon.
   - A safe duplicate is created (your original is never touched).
   - The duplicate opens and a new sheet named **"Excel AI Chat"** appears.
3. Type any question or instruction in the **Message** box (cell B3).
4. Click **Excel AI → Send**.
   - For questions → AI replies in the chat panel.
   - For instructions → AI generates and runs code, saves a new version, replies in chat.
5. Keep typing. The AI remembers the conversation within the session.

### Example messages

```
Q&A mode (no workbook change):
  how many rows have Status = Pending?
  what is the total GST amount in Sheet2?
  explain what GSTR-2A reconciliation means
  which GSTIN appears most often?
  are there any duplicate invoice numbers?

Action mode (modifies workbook + saves new version):
  filter rows where Invoice Amount > 500000
  add a Financial Year column based on the Date column
  remove duplicate rows in Sheet1
  merge Sheet1 and Sheet2 on GSTIN
  sort by Invoice Date descending
  create a summary sheet with total sales by state
  highlight rows where Status is Pending in yellow
```

---

## Distributing to another CA or team member

Give them:

1. `ExcelAI.xlam` (the compiled add-in)
2. The entire Python folder: `excel_ai_addin.py`, `main.py`, `deepseek_client.py`,
   `code_executor.py`, `file_parser.py`, `config.py`, `requirements.txt`

They need to:

```bash
pip install xlwings openai pandas openpyxl xlsxwriter
xlwings addin install
# restart Excel
```

Then load `ExcelAI.xlam` via File → Options → Add-ins, set their own
`DEEPSEEK_API_KEY`, configure xlwings Settings to point at their Python folder,
and they're done.

---

## Troubleshooting

| Problem | Fix |
|---------|-----|
| "RunPython is not defined" | `xlwings addin install` was not run, or Excel was not restarted |
| "No module named file_parser" | PYTHONPATH in xlwings Settings is not pointing to the folder with `excel_ai_addin.py` |
| "No module named openai" | `pip install openai` |
| Chat sheet disappears | Click **Excel AI → Show Chat** to recreate it |
| Cells not coloured (macOS) | macOS xlwings uses AppleScript — `api.Interior.Color` may be unsupported; the chat messages still appear, just without colour |
| "DEEPSEEK_API_KEY not set" | Set the env var in PowerShell before launching Excel, or paste the key in `config.py` |
| Add-in tab missing after restart | File → Options → Add-ins → Manage: Excel Add-ins → verify ExcelAI.xlam is ticked |

---

## macOS note

xlwings works on macOS but uses AppleScript instead of COM. The chat text will
appear correctly. Some colour styling (`Interior.Color`, `Font.Color`) may silently
fail on macOS — the panel will look unstyled but remain fully functional.

---

## Architecture overview

```
Excel Ribbon button
        │
        │ VBA Sub → RunPython "..."
        ▼
excel_ai_addin.py   ← you are here
  ├─ open_in_ai()          copy workbook, build Chat sheet
  ├─ chat_send()           classify → Q&A or Action
  │     ├─ _classify_message()    heuristic: question? → qa, verb? → action
  │     ├─ _handle_qa()           DeepSeek chat API, NO code execution
  │     └─ _handle_action()       Resolver → Coder → execute_code()
  ├─ chat_clear()          wipe history rows
  └─ show_chat_sheet()     activate / recreate Chat sheet
        │
        ├── deepseek_client.py   (Resolver + Coder pipeline)
        ├── code_executor.py     (exec + auto-corrector)
        ├── file_parser.py       (Excel ingestion)
        ├── main.py              (save, versioning, audit log)
        └── config.py            (API key, model)
```

---

## Upgrading from the old cell-based add-in

If you previously used the old `excel_ai_addin.py` (which read from cell B5
and wrote to cell B6), the new version is a drop-in replacement:

- **Keep** all other Python files unchanged.
- **Replace** only `excel_ai_addin.py` with the new version.
- **Replace** the VBA in Module1 with the four macros above.
- **Add** the two new ribbon buttons (ChatClear, ShowChatSheet).
- Remove the old B5/B6 UI cells from any templates if you had them.