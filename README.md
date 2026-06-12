# Excel AI

**AI-powered Excel automation for Indian CA and accounting workflows.**

Type plain-English instructions — the tool generates and executes Python/pandas code on your spreadsheet, saving versioned outputs automatically. Powered by [DeepSeek V3](https://platform.deepseek.com).

---

## Features

- **Natural language → Excel** — describe what you want ("filter invoices above 5 lakh", "add a Financial Year column", "merge Sheet1 and Sheet2 on GSTIN")
- **Indian CA workflows** — lakh/crore number parsing, Indian date formats (DD/MM/YYYY), fiscal year (April–March), PAN/Aadhaar detection, currency prefix handling
- **Safe by default** — always writes a new timestamped version; original file is never modified
- **Self-correcting** — up to 3 automatic retry attempts with targeted error hints
- **Audit log** — every instruction and generated code is logged next to the output file
- **CA health report** — detects duplicate rows, suspicious totals, pivot sheets, draft filenames, and sensitive data on load

---

## Quick Start

### 1. Get a DeepSeek API key

Sign up at [https://platform.deepseek.com](https://platform.deepseek.com) → API Keys.
The free tier is sufficient for most CA workflows.

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. Set your API key

**Recommended (keeps key out of source code):**

```bash
# Windows PowerShell
$env:DEEPSEEK_API_KEY = "sk-your-key-here"

# macOS / Linux
export DEEPSEEK_API_KEY="sk-your-key-here"
```

Or paste it directly into `config.py` on the `DEEPSEEK_API_KEY` line.

### 4. Run

```bash
python main.py
```

A file picker will open. Select your `.xlsx`, `.xls`, or `.xlsm` file and start typing instructions.

---

## Example Instructions

```
filter rows where 'Invoice Amount' > 500000
add a Financial Year column based on 'Date'
remove duplicate rows in Sheet1
create a summary sheet with total sales by state
highlight rows where 'Status' is 'Pending' in yellow
create a bar chart of monthly sales on Sheet2
merge Sheet1 and Sheet2 on 'GSTIN'
```

---

## Commands (at the instruction prompt)

| Command | What it does |
|---------|-------------|
| *(blank line)* | Submit multi-line instruction |
| `save` / `s` | Execute all queued steps, save versioned output |
| `undo` | Remove last queued step, or roll back last saved version |
| `warn` | Reprint the CA health report |
| `sheets` | List all sheet names and row counts |
| `exit` / `q` | Execute remaining steps, save, and quit |

---

## Project Structure

```
excel_ai/
├── main.py            — Orchestration, versioning, audit log, REPL loop
├── deepseek_client.py — DeepSeek API client, two-stage Resolver→Coder pipeline
├── code_executor.py   — Exec layer, auto-fixers, self-correction retry loop
├── file_parser.py     — Excel ingestion, dtype inference, CA preprocessing
├── config.py          — API key + model selection
└── requirements.txt
```

---

## Configuration

Edit `config.py` to switch models:

```python
DEEPSEEK_MODEL = "deepseek-chat"      # Default — fast, cheap, great for code
DEEPSEEK_MODEL = "deepseek-reasoner"  # For complex multi-condition logic (slower)
```

---

## Supported File Formats

| Format | Support |
|--------|---------|
| `.xlsx` | Full |
| `.xlsm` | Full (VBA macros are stripped on save — keep original as backup) |
| `.xls` | Requires `xlrd==1.2.0` — see `requirements.txt` |

---

## Safety

- The original file is **never modified**. All changes go to a new versioned copy: `{filename}_{YYYYMMDD_HHMMSS}_v1.xlsx`
- Versioned outputs older than 7 days are auto-deleted (configurable in `config.py`)
- AI-generated code runs in an isolated `exec()` context with no filesystem access beyond the injected `filepath` variable

---

## Contributing

Pull requests welcome. Key areas for improvement:

- Post-execution task validator
- Web UI / FastAPI wrapper
- Excel add-in (`xlwings` or Office JS) — see `ADDIN_GUIDE.md` for the roadmap
- Additional Indian accounting patterns

---

## License

MIT License — see `LICENSE`.

---

## Acknowledgements

Built with [DeepSeek](https://deepseek.com), [pandas](https://pandas.pydata.org), and [openpyxl](https://openpyxl.readthedocs.io).
