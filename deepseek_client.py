"""
deepseek_client.py  —  DeepSeek API interface

All AI calls go through the DeepSeek OpenAI-compatible endpoint.
Model is configured in config.py (default: deepseek-chat / DeepSeek V3).

API docs   : https://platform.deepseek.com/api-docs
Model list : https://platform.deepseek.com/api-docs/pricing

Public API
──────────
  get_code_from_deepseek()   — two-stage Resolver → Coder pipeline (main entry point)
  make_corrector()           — factory returning a self-correction callable for execute_code
  detect_operation_type()    — classify instruction by op type (data / chart / formatting …)
  resolve_column_name()      — fuzzy column name matcher against loaded sheets
  normalise_lakh_crore()     — expand "12.5 lakh" → 1250000 in instruction text
  format_indian_currency()   — format floats as ₹1,23,45,678 (Indian lakh/crore style)
  build_column_synonym_map() — synonym lookup dict for column names
  print_session_tokens()     — print cumulative token usage for the session
"""

import re
import time
import difflib
import requests

from config import DEEPSEEK_API_KEY, DEEPSEEK_MODEL, MODEL_CFG

_DEEPSEEK_URL = "https://api.deepseek.com/v1/chat/completions"

# ─── Session token counter ────────────────────────────────────────────────────
_SESSION = {"in": 0, "out": 0, "total": 0, "calls": 0}


# ══════════════════════════════════════════════════════════════════════════════
#  LAKH / CRORE INSTRUCTION NORMALISER
#  Converts "12.5 lakh" → "1250000" in the instruction before Resolver sees it.
# ══════════════════════════════════════════════════════════════════════════════

_LAKH_CRORE_RE = re.compile(
    r"([\d,]+(?:\.\d+)?)\s*(lakh|lac|l\b|crore|cr\b|cr\.)",
    re.IGNORECASE,
)


def normalise_lakh_crore(text: str) -> str:
    """
    Replace lakh/crore suffixes with raw integer equivalents.
      "filter where value > 12.5 lakh" → "filter where value > 1250000"
      "sum > 3.2 crore"                → "sum > 32000000"
    """
    def _replace(m: re.Match) -> str:
        num_str = m.group(1).replace(",", "")
        suffix  = m.group(2).lower()
        try:
            num = float(num_str)
        except ValueError:
            return m.group(0)
        raw = int(num * 10_000_000) if suffix in ("crore", "cr", "cr.") else int(num * 100_000)
        return str(raw)
    return _LAKH_CRORE_RE.sub(_replace, text)


# ══════════════════════════════════════════════════════════════════════════════
#  INDIAN CURRENCY FORMATTER
# ══════════════════════════════════════════════════════════════════════════════

def format_indian_currency(value: float) -> str:
    """
    Format a number in Indian lakh/crore comma style with ₹ prefix.
      1234567  → "₹12,34,567"
      10000000 → "₹1,00,00,000"
    """
    negative  = value < 0
    s         = str(int(round(abs(value))))
    if len(s) <= 3:
        formatted = s
    else:
        last3 = s[-3:]
        rest  = s[:-3]
        parts = []
        while len(rest) > 2:
            parts.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            parts.append(rest)
        parts.reverse()
        formatted = ",".join(parts) + "," + last3
    return f"{'−' if negative else ''}₹{formatted}"


# ══════════════════════════════════════════════════════════════════════════════
#  COLUMN SYNONYM MAP  (fuzzy column name matching)
# ══════════════════════════════════════════════════════════════════════════════

def build_column_synonym_map(sheets: dict) -> dict[str, str]:
    """
    Return {lowercased_variant → exact_column_name} for every column in every sheet.
    Used by resolve_column_name() to map imprecise user terms to exact names.
    """
    _SYNONYMS = {
        "total":   ["amount", "value", "sum", "net", "gross"],
        "qty":     ["quantity", "units", "count"],
        "date":    ["dt", "on", "at", "time"],
        "invoice": ["inv", "bill", "challan"],
        "party":   ["vendor", "customer", "client", "name"],
        "gstin":   ["gst", "tax id"],
        "rate":    ["price", "unit price", "mrp"],
    }
    synonym_map: dict[str, str] = {}
    for _sheet_name, data in sheets.items():
        for col in data["schema"]["columns"]:
            lower_col = col.lower().replace(" ", "")
            synonym_map[lower_col]    = col
            synonym_map[col.lower()]  = col
            for key, aliases in _SYNONYMS.items():
                if key in lower_col:
                    for alias in aliases:
                        synonym_map[alias.replace(" ", "")] = col
    return synonym_map


def resolve_column_name(user_term: str, sheets: dict) -> str | None:
    """
    Find the best-matching exact column name for a user-typed term.
    Returns None if no close match found (similarity < 0.6).
    """
    synonym_map = build_column_synonym_map(sheets)
    cleaned = user_term.lower().strip().replace(" ", "")
    if cleaned in synonym_map:
        return synonym_map[cleaned]
    all_cols  = [c for data in sheets.values() for c in data["schema"]["columns"]]
    all_lower = [c.lower() for c in all_cols]
    matches = difflib.get_close_matches(cleaned, all_lower, n=1, cutoff=0.6)
    if matches:
        return all_cols[all_lower.index(matches[0])]
    return None


def print_session_tokens() -> None:
    if _SESSION["calls"] == 0:
        return
    print(
        f"\n   ┌─ Session token summary\n"
        f"   │  Calls  : {_SESSION['calls']}\n"
        f"   │  Input  : {_SESSION['in']:,} tokens\n"
        f"   │  Output : {_SESSION['out']:,} tokens\n"
        f"   │  Total  : {_SESSION['total']:,} tokens\n"
        f"   └{'─'*35}"
    )


# ══════════════════════════════════════════════════════════════════════════════
#  CORE API CALLER
# ══════════════════════════════════════════════════════════════════════════════

def call_deepseek(
    prompt:       str,
    system:       str  = "",
    api_key:      str  = "",
    label:        str  = "",
    extract_code: bool = True,
    max_tokens:   int  = 8192,
    model:        str  = "",
) -> str:
    """
    Single call to the DeepSeek chat completions endpoint.
    Handles rate-limiting with exponential back-off.
    """
    api_key = api_key or DEEPSEEK_API_KEY
    model   = model   or DEEPSEEK_MODEL

    if not api_key:
        raise RuntimeError(
            "DeepSeek API key not set. "
            "Set the DEEPSEEK_API_KEY environment variable or paste your key in config.py. "
            "Get one at https://platform.deepseek.com → API Keys."
        )

    if label:
        print(f"\n   [{label}] calling DeepSeek…", end="", flush=True)

    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type":  "application/json",
    }

    messages = []
    if system:
        messages.append({"role": "system", "content": system})
    messages.append({"role": "user", "content": prompt})

    payload = {
        "model":       model,
        "messages":    messages,
        "temperature": 0.0,
        "max_tokens":  max_tokens,
    }

    for attempt in range(4):
        try:
            resp = requests.post(_DEEPSEEK_URL, headers=headers, json=payload, timeout=90)
        except requests.exceptions.Timeout:
            raise RuntimeError("DeepSeek API timed out — check your internet connection.")
        except requests.exceptions.ConnectionError:
            raise RuntimeError("Cannot reach DeepSeek API — check your internet connection.")

        if resp.status_code == 200:
            break

        if resp.status_code == 429:
            wait = [30, 60, 120][min(attempt, 2)]
            print(f" rate-limited, waiting {wait}s…", end="", flush=True)
            time.sleep(wait)
            continue

        if resp.status_code == 401:
            raise RuntimeError(
                "DeepSeek API key rejected. "
                "Check your key in config.py or the DEEPSEEK_API_KEY env var. "
                "Get one at https://platform.deepseek.com → API Keys."
            )
        if resp.status_code == 402:
            raise RuntimeError(
                "DeepSeek account has insufficient balance. "
                "Top up at https://platform.deepseek.com."
            )

        raise RuntimeError(f"DeepSeek API error {resp.status_code}: {resp.text[:400]}")
    else:
        raise RuntimeError("DeepSeek rate limit persists after retries. Wait a few minutes.")

    data = resp.json()
    try:
        text = data["choices"][0]["message"]["content"]
    except (KeyError, IndexError) as e:
        raise RuntimeError(f"Unexpected DeepSeek response structure: {e}\n{data}") from e

    usage   = data.get("usage", {})
    in_tok  = usage.get("prompt_tokens",     0)
    out_tok = usage.get("completion_tokens", 0)
    tot_tok = usage.get("total_tokens",      0)

    if in_tok:
        _SESSION["in"]    += in_tok
        _SESSION["out"]   += out_tok
        _SESSION["total"] += tot_tok
        _SESSION["calls"] += 1
        print(f" done │ in={in_tok:,} out={out_tok:,} total={tot_tok:,}")
    else:
        _SESSION["calls"] += 1
        print(f" done ({len(text)} chars)")

    return _extract_code(text) if extract_code else text.strip()


def call_ai(
    prompt:       str,
    system:       str        = "",
    model_cfg:    dict | None = None,
    label:        str         = "",
    extract_code: bool        = True,
    max_tokens:   int         = 8192,
) -> str:
    cfg = model_cfg or MODEL_CFG
    return call_deepseek(
        prompt,
        system=system,
        api_key=cfg.get("api_key", DEEPSEEK_API_KEY),
        label=label,
        extract_code=extract_code,
        max_tokens=max_tokens,
        model=cfg.get("model", DEEPSEEK_MODEL),
    )


# ══════════════════════════════════════════════════════════════════════════════
#  OPERATION CLASSIFICATION
# ══════════════════════════════════════════════════════════════════════════════

_OPERATION_KEYWORDS: dict[str, list[str]] = {
    "formatting": [
        "table", "highlight", "color", "colour", "bold", "italic", "font",
        "format as table", "make table", "border", "fill", "data bar",
        "freeze", "cell color", "row color", "conditional formatting",
        "shade", "background color",
    ],
    "chart": [
        "chart", "plot", "graph", "pie", "histogram", "visualize",
        "bar chart", "line chart", "scatter", "heatmap",
    ],
    "cleanse": [
        "clean", "trim", "standardize", "normalise", "normalize",
        "fix date", "capitalize", "strip", "remove duplicates",
        "deduplicate", "dedup",
    ],
    "validate": [
        "validate", "enforce", "restrict", "lock", "drop-down",
        "dropdown", "data validation", "allow only", "limit to",
    ],
    "summary": [
        "summary", "summarize", "summarise", "pivot", "aggregate",
        "group by", "create sheet", "new sheet", "add sheet",
    ],
    "join": [
        "match", "join", "merge", "vlookup", "xlookup", "lookup",
        "bring over", "combine sheets", "link sheets",
    ],
}


def detect_operation_type(instruction: str) -> str:
    lower  = instruction.lower()
    scores = {op: sum(1 for k in kws if k in lower) for op, kws in _OPERATION_KEYWORDS.items()}
    best   = max(scores.values())
    if best == 0:
        return "data"
    for op, s in scores.items():
        if s == best:
            return op
    return "data"


# ══════════════════════════════════════════════════════════════════════════════
#  CODE FENCE EXTRACTION
# ══════════════════════════════════════════════════════════════════════════════

def _extract_code(raw: str) -> str:
    m = re.search(r"```[Pp]ython\s*\n(.*?)```", raw, re.DOTALL)
    if not m:
        m = re.search(r"```\s*\n(.*?)```", raw, re.DOTALL)
    if m:
        return m.group(1).strip()
    return "\n".join(l for l in raw.splitlines() if not l.strip().startswith("```")).strip()


# ══════════════════════════════════════════════════════════════════════════════
#  RESOLVER OUTPUT VALIDATION
# ══════════════════════════════════════════════════════════════════════════════

def _validate_resolver_output(original: str, output: str) -> str:
    out = output.strip()
    if len(out) < 5:
        return original
    if any(s in out for s in ("def ", "import ", "```", "pd.", "np.", "df[")):
        return original
    if len(out) < len(original) * 0.60:
        print(f"   [Resolver] output too short ({len(out)} vs {len(original)}) — using original.")
        return original
    return out


# ══════════════════════════════════════════════════════════════════════════════
#  LEAN CONTEXT BUILDER
#  Sends column names + categorical unique values + 5-row sample per sheet.
# ══════════════════════════════════════════════════════════════════════════════

def _build_lean_context(sheets: dict) -> str:
    ctx = ""
    for name, data in sheets.items():
        df     = data["dataframe"]
        sample = df.head(5).to_csv(index=False)

        cat_info = {}
        for col in df.select_dtypes(include="object").columns:
            try:
                nuniq = df[col].nunique(dropna=True)
                if 0 < nuniq <= 25:
                    vals = sorted(str(v) for v in df[col].dropna().unique())
                    cat_info[col] = vals
            except Exception:
                pass

        cat_str = ""
        if cat_info:
            cat_str = "Categorical values (use these to identify the right column):\n"
            for col, vals in cat_info.items():
                display = vals[:12]
                more    = f" … +{len(vals)-12} more" if len(vals) > 12 else ""
                cat_str += f"  '{col}': {display}{more}\n"

        ctx += (
            f"\nSheet: '{name}'\n"
            f"Columns: {data['schema']['columns']}\n"
            f"Dtypes:  {data['schema']['dtypes']}\n"
            f"Shape:   {data['schema']['shape']}\n"
            f"{cat_str}"
            f"Sample (5 rows):\n{sample}\n---\n"
        )
    return ctx


# ══════════════════════════════════════════════════════════════════════════════
#  CODE GENERATION RULES
# ══════════════════════════════════════════════════════════════════════════════

_RULES = """\
RULES (no exceptions):
R0  — Data ops: pandas ONLY. No load_workbook/openpyxl/pd.read_excel/pd.ExcelWriter.
R1  — pd.to_numeric(df['col'], errors='coerce') before any arithmetic.
R2  — Imports: PatternFill→openpyxl.styles | DataBarRule→openpyxl.formatting.rule | get_column_letter→openpyxl.utils
R3  — Formatting/chart ops: load_workbook(filepath) → modify → wb.save(filepath). ONE save at end.
R4  — NEVER redefine filepath. NEVER pd.read_excel(filepath). Use df=sheets['Name'].
R5  — NEVER pd.ExcelWriter. Use sheets['Name']=df for new/updated sheets.
R6  — Series comparisons: (df['col']>=0.8)&(df['col']<=1.5)  NOT  0.8<=df['col']<=1.5
R7  — Multi-condition labels → np.select() in priority order:
        conditions=[c1,c2,c3]; choices=['L1','L2','L3']
        df['col']=np.select(conditions,choices,default='Other')
R8  — pd, np pre-imported. sheets={name:DataFrame}. filepath=live variable.
R9  — NEVER import matplotlib or seaborn. Charts MUST use openpyxl BarChart/PieChart:
        from openpyxl.chart import BarChart, Reference
        from openpyxl.chart import PieChart, Reference
R10 — ONLY use column names that appear VERBATIM in the schema. NEVER invent names.
      Before writing df['ColName'], verify it appears in the Columns list.
R11 — Quarter-on-Quarter analysis pattern:
        df['Date'] = pd.to_datetime(df['DateCol'], errors='coerce')
        df['Quarter'] = df['Date'].dt.to_period('Q').astype(str)
        qtr = df.groupby('Quarter')['ValueCol'].sum().sort_index()
        qtr_pct = qtr.pct_change() * 100
R12 — Indian number format: 1 Crore = 1,00,00,000 = 10_000_000. To convert:
        df['Value_Cr'] = pd.to_numeric(df['RawCol'], errors='coerce') / 10_000_000
R13 — All monetary output must use ₹ symbol + Indian comma format.
        def fmt_inr(v):
            s=str(int(round(abs(v)))); last3=s[-3:]; rest=s[:-3]
            parts=[]
            while len(rest)>2: parts.append(rest[-2:]); rest=rest[:-2]
            if rest: parts.append(rest)
            parts.reverse()
            return ('−' if v<0 else '')+'₹'+(','.join(parts)+','+last3 if rest else '₹'+s)
        df['Formatted']=df['Amount'].apply(fmt_inr)
R14 — All date columns written to Excel must use DD/MM/YYYY format:
        df['Date'] = pd.to_datetime(df['DateCol'], errors='coerce', dayfirst=True)
        df['Date'] = df['Date'].dt.strftime('%d/%m/%Y')
R15 — When creating a new sheet or transferring rows to a new sheet, ALWAYS use:
        sheets['NewSheetName'] = new_df
      The new sheet name must be a valid string ≤ 31 characters.
R16 — When moving/transferring rows from one sheet to another:
        src = sheets['Source'].copy()
        moved = src[condition].copy()
        remaining = src[~condition].copy().reset_index(drop=True)
        sheets['Destination'] = moved.reset_index(drop=True)
        sheets['Source'] = remaining
      Always update BOTH the source sheet AND the destination sheet in sheets dict."""


# ══════════════════════════════════════════════════════════════════════════════
#  OPERATION TEMPLATES
# ══════════════════════════════════════════════════════════════════════════════

def _op_template(op_type: str, sheet: str) -> str:
    t = {
        "data": f"""\
df=sheets['{sheet}'].copy()
# vectorised pandas/numpy only — verify every df['col'] name against the schema
# multi-label: conditions=[c1,c2]; choices=['A','B']; df['col']=np.select(conditions,choices,default='X')
sheets['{sheet}']=df""",

        "formatting": f"""\
from openpyxl import load_workbook
wb=load_workbook(filepath); ws=wb['{sheet}']
headers=[ws.cell(1,c).value for c in range(1,ws.max_column+1)]
# apply formatting with openpyxl styles
wb.save(filepath)""",

        "chart": f"""\
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart import PieChart
import pandas as pd

df = sheets['{sheet}'].copy()

# Step 1: aggregate — use EXACT column names from schema
# agg = df.groupby('ExactGroupCol')['ExactValueCol'].sum().reset_index()
# agg.columns = ['Label', 'Value']

# Step 2: load workbook and create/get destination sheet
wb = load_workbook(filepath)
ws_chart = wb.create_sheet('Chart Data') if 'Chart Data' not in wb.sheetnames else wb['Chart Data']

# Step 3: write aggregated data
ws_chart['A1'] = 'Label'
ws_chart['B1'] = 'Value'
for i, row in enumerate(agg.itertuples(index=False), start=2):
    ws_chart.cell(i, 1, str(row[0]))
    ws_chart.cell(i, 2, float(row[1]) if row[1] == row[1] else 0)

# Step 4: build BarChart
chart = BarChart()
chart.type = 'col'
chart.style = 10
chart.title = 'Chart Title'
nrows = len(agg)
data  = Reference(ws_chart, min_col=2, min_row=1, max_row=nrows + 1)
cats  = Reference(ws_chart, min_col=1, min_row=2, max_row=nrows + 1)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.width = 20; chart.height = 15
ws_chart.add_chart(chart, 'D2')
wb.save(filepath)""",

        "cleanse": f"""\
df=sheets['{sheet}'].copy()
# strip/title/dedup as needed — use EXACT column names from schema
sheets['{sheet}']=df""",

        "summary": f"""\
src=sheets['{sheet}'].copy()
# use EXACT column names from schema
summary=src.groupby('ExactGroupCol').agg(count=('ExactGroupCol','count')).reset_index()
sheets['Summary']=summary""",

        "join": f"""\
df1=sheets['{sheet}'].copy(); df2=sheets['Other'].copy()
result=df1.merge(df2[['ExactKey','ExactVal']],on='ExactKey',how='left')
sheets['{sheet}']=result""",
    }
    return t.get(op_type, t["data"])


# ══════════════════════════════════════════════════════════════════════════════
#  SCHEMA DICT LITERAL  (injected into every correction prompt)
# ══════════════════════════════════════════════════════════════════════════════

def _build_schema_dict_literal(full_context: str) -> str:
    """
    Parse full_context and produce a Python dict literal:
        SCHEMA = {
            'Sheet1': ['ColA', 'ColB', ...],
            'Sheet2': ['ColX', 'ColY', ...],
        }
    Injected at the top of every correction prompt for unambiguous column names.
    """
    lines  = full_context.splitlines()
    blocks: dict[str, list] = {}
    current_sheet = None

    for line in lines:
        sheet_m = re.match(r"Sheet:\s*['\"]?(.+?)['\"]?\s*$", line.strip())
        if sheet_m:
            current_sheet = sheet_m.group(1).strip()
            blocks[current_sheet] = []
            continue

        col_m = re.match(r"(?:Exact column names|Columns):\s*(\[.+?\])\s*$", line.strip())
        if col_m and current_sheet is not None:
            try:
                import ast as _ast
                cols = _ast.literal_eval(col_m.group(1))
                blocks[current_sheet] = cols
            except Exception:
                pass

    if not blocks:
        return ""

    lines_out = ["SCHEMA = {  # ← USE ONLY THESE EXACT NAMES — copy verbatim"]
    for sheet, cols in blocks.items():
        lines_out.append(f"    {repr(sheet)}: {cols},")
    lines_out.append("}")
    return "\n".join(lines_out)


# ══════════════════════════════════════════════════════════════════════════════
#  SELF-CORRECTION FACTORY
# ══════════════════════════════════════════════════════════════════════════════

def make_corrector(instruction: str, full_context: str, model_cfg: dict | None = None):
    cfg     = model_cfg or MODEL_CFG
    api_key = cfg.get("api_key", DEEPSEEK_API_KEY)
    model   = cfg.get("model",   DEEPSEEK_MODEL)

    schema_dict = _build_schema_dict_literal(full_context)

    cat_lines = [
        l.strip() for l in full_context.splitlines()
        if l.strip().startswith("'") and "': [" in l
    ]
    cat_block = "\n".join(cat_lines) if cat_lines else ""

    def _correct(bad_code: str, error: str) -> str:
        e = error.lower()

        clean_code = "\n".join(
            line for line in bad_code.splitlines()
            if "RULE-01" not in line and "auto-injected .copy()" not in line.lower()
        )

        hint = ""

        if "matplotlib" in e and ("modulenotfounderror" in e or "importerror" in e or "no module" in e):
            hint = (
                "⚠ matplotlib is NOT installed and must NEVER be used.\n"
                "  REWRITE the entire chart using openpyxl BarChart:\n"
                "  from openpyxl import load_workbook\n"
                "  from openpyxl.chart import BarChart, Reference\n"
                "  wb = load_workbook(filepath)\n"
                "  ws = wb.create_sheet('SheetName')\n"
                "  chart = BarChart()\n"
                "  data = Reference(ws, min_col=2, min_row=1, max_row=N+1)\n"
                "  cats = Reference(ws, min_col=1, min_row=2, max_row=N+1)\n"
                "  chart.add_data(data, titles_from_data=True)\n"
                "  chart.set_categories(cats)\n"
                "  ws.add_chart(chart, 'D2')\n"
                "  wb.save(filepath)"
            )
        elif "not a valid coordinate" in e:
            hint = "⚠ Use pandas df['col'], not ws['col']. Rewrite as pandas."
        elif "filenotfounderror" in e or "no such file" in e:
            hint = "⚠ Remove any filepath='...' line. filepath is pre-injected."
        elif "read_excel" in e:
            hint = "⚠ Replace pd.read_excel(filepath) with df=sheets['Name'].copy()"
        elif "excelwriter" in e:
            hint = "⚠ Replace ExcelWriter block with sheets['Name']=df."
        elif "truth value" in e or "ambiguous" in e:
            hint = "⚠ Use (df['col']>=x)&(df['col']<=y) not x<=df['col']<=y."
        elif "keyerror" in e:
            hint = (
                "⚠ WRONG column or sheet name — a name in the code does NOT exist.\n\n"
                f"{schema_dict}\n\n"
                "MANDATORY: Verify EVERY df['...'] and sheets['...'] against SCHEMA above.\n"
                "Do NOT invent names. Do NOT add suffixes.\n"
            )
            if cat_block:
                hint += f"Categorical values to help identify the right column:\n{cat_block}\n"
        elif "nameerror" in e and "not defined" in e:
            m_ne = re.search(r"name '(\w+)' is not defined", error)
            hint = f"⚠ '{m_ne.group(1) if m_ne else '?'}' not imported — add import."
        elif "length mismatch" in e or ("valueerror" in e and "elements" in e):
            hint = (
                "⚠ Column count mismatch when renaming — count the actual columns "
                "in the result DataFrame before assigning .columns = [...].\n"
                f"{schema_dict}"
            )
        elif "valueerror" in e and ("argmin" in e or "argmax" in e):
            hint = (
                "⚠ Empty DataFrame after filtering — the filter value doesn't exist.\n"
                f"Check categorical values:\n{cat_block}\n"
                "Use the EXACT string as it appears in the data."
            )
        elif "period" in e or "to_period" in e:
            hint = (
                "⚠ Quarter extraction error. Use:\n"
                "  df['Date'] = pd.to_datetime(df['DateCol'], errors='coerce')\n"
                "  df = df.dropna(subset=['Date'])\n"
                "  df['Quarter'] = df['Date'].dt.to_period('Q').astype(str)"
            )
        elif "dtype" in e and "common" in e:
            hint = (
                "⚠ np.select() dtype mismatch — all choices and default must be same type.\n"
                "Make every choice a string: choices=['A', 'B', 'C'], default='Other'"
            )
        elif "cannot insert" in e and "already exists" in e:
            col_m = re.search(r"cannot insert (\w+)", error)
            bad_col = col_m.group(1) if col_m else "a column"
            hint = (
                f"⚠ Column '{bad_col}' already exists. Drop it first:\n"
                f"  df = df.drop(columns=['{bad_col}'], errors='ignore')"
            )

        rewrite = (
            "REWRITE ENTIRELY using pandas (df=sheets['Name'].copy() / sheets['Name']=df)."
            if "not a valid coordinate" in e or ("matplotlib" in e and "no module" in e)
            else "SURGICAL FIX ONLY — change only the broken line(s)."
        )

        prompt = f"""Fix this broken Python code. {rewrite}

━━━ SCHEMA (copy column names VERBATIM from here) ━━━
{schema_dict}

━━━ ERROR ━━━
{error}

━━━ HINT ━━━
{hint}

━━━ INSTRUCTION ━━━
{instruction}

━━━ BROKEN CODE ━━━
```python
{clean_code}
```

{_RULES}

CRITICAL: Every df['col'] and sheets['name'] MUST match the SCHEMA exactly.
Return ONLY the fixed code in a ```python block."""

        return call_ai(
            prompt,
            model_cfg={"api_key": api_key, "model": model},
            label="AI[fix]",
            extract_code=True,
            max_tokens=8192,
        )

    return _correct


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN ENTRY POINT  —  two-stage Resolver → Coder pipeline
# ══════════════════════════════════════════════════════════════════════════════

def get_code_from_deepseek(sheets: dict, instruction: str, model_cfg: dict | None = None) -> str:
    """
    Two-stage pipeline:
      Stage 0 — Expand lakh/crore suffixes in the instruction.
      Stage 1 — Resolver: map vague column/category refs to exact names.
      Stage 2 — Coder: generate code using the resolved instruction.
    """
    cfg     = model_cfg or MODEL_CFG
    api_key = cfg.get("api_key", DEEPSEEK_API_KEY)
    model   = cfg.get("model",   DEEPSEEK_MODEL)

    if not sheets:
        raise ValueError("No sheets loaded.")

    # Stage 0: Expand lakh/crore
    instruction = normalise_lakh_crore(instruction)

    lean_ctx         = _build_lean_context(sheets)
    real_sheet_names = list(sheets.keys())
    primary_sheet    = real_sheet_names[0]
    sheet_names_str  = ", ".join(f"'{n}'" for n in real_sheet_names)
    op_type          = detect_operation_type(instruction)

    col_reference = "\n".join(
        f"  Sheet '{n}': {d['schema']['columns']}"
        for n, d in sheets.items()
    )

    # Stage 1: Resolver
    print("   Resolver mapping column names...")
    resolver_prompt = f"""You are mapping vague column/category references to EXACT names.

Excel sheet columns and categorical values:
{lean_ctx}

User instruction: "{instruction}"

Task:
1. Rewrite the instruction replacing EVERY vague reference with the EXACT column name from the schema.
2. Use the "Categorical values" section to identify which column contains values like
   "Enterprise Software", "Maharashtra", etc.
3. Map geographic terms (state, region, city) to the column whose values are Indian state names.
4. If a referenced concept has NO matching column, leave it as-is.
5. Do NOT change any logic, filters, or numeric values.
6. Do NOT output code, bullets, or explanations — plain text rewritten instruction only.
7. If all column names already match exactly, return the instruction UNCHANGED.

Return plain text only."""

    raw = call_ai(
        resolver_prompt,
        model_cfg={"api_key": api_key, "model": model},
        label="Resolver",
        extract_code=False,
        max_tokens=2048,
    )
    rephrased = _validate_resolver_output(instruction, raw)
    print(f"   Understood: {rephrased[:180]}{'…' if len(rephrased)>180 else ''}")

    # Stage 2: Coder
    print("   AI writing the code...")

    code_prompt = f"""You are a Python/pandas expert writing executable Excel automation code.
Return ONLY a ```python code block. No explanation.

━━━ AVAILABLE COLUMNS (read this first — use ONLY these exact names) ━━━
{col_reference}

━━━ SHEETS AVAILABLE ━━━
{sheet_names_str}  (primary: '{primary_sheet}')

━━━ FILE STRUCTURE ━━━
{lean_ctx}

━━━ INSTRUCTION ━━━
{rephrased}

━━━ OPERATION TYPE ━━━
{op_type}

━━━ TEMPLATE ━━━
{_op_template(op_type, primary_sheet)}

━━━ RULES ━━━
{_RULES}"""

    return call_ai(
        code_prompt,
        model_cfg={"api_key": api_key, "model": model},
        label="AI[code]",
        extract_code=True,
        max_tokens=8192,
    )



# ── backward-compat alias (for any code that still calls get_code_from_groq) ──
# This project was originally backed by Groq. The alias ensures old call sites
# continue to work without changes. New code should call get_code_from_deepseek.
get_code_from_groq = get_code_from_deepseek