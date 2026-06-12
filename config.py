"""
config.py  —  Excel AI configuration

Backend : DeepSeek  (https://platform.deepseek.com)
Model   : deepseek-chat  (DeepSeek V3 — fast, 64K context, OpenAI-compatible API)

Available models
────────────────
  deepseek-chat      → DeepSeek V3  (best for code generation — use this)
  deepseek-reasoner  → DeepSeek R1  (chain-of-thought, slower, for complex logic)

Setup
─────
1. Get a free API key at  https://platform.deepseek.com  → API Keys
2. Set it as an environment variable (recommended):

       Windows PowerShell : $env:DEEPSEEK_API_KEY = "sk-..."
       macOS / Linux      : export DEEPSEEK_API_KEY="sk-..."

   OR paste your key directly on the DEEPSEEK_API_KEY line below (not recommended
   for shared / public use — the env-var approach keeps your key out of source code).

3. Run:  python main.py
"""

import os

# ── API key ───────────────────────────────────────────────────────────────────
# Reads from the environment variable DEEPSEEK_API_KEY.
# Fallback: paste your key as a string here — e.g. "sk-abc123..."
# Leave as "" if you always set the env var.
DEEPSEEK_API_KEY: str = os.getenv("DEEPSEEK_API_KEY", "")

# ── Model selection ───────────────────────────────────────────────────────────
# "deepseek-chat"     → DeepSeek V3  (fast, low cost, best for code gen — default)
# "deepseek-reasoner" → DeepSeek R1  (step-by-step reasoning, slower, use for
#                                      complex multi-condition logic)
DEEPSEEK_MODEL: str = "deepseek-v4-pro"

# ── Backend tag (informational only) ─────────────────────────────────────────
BACKEND: str = "deepseek"

# ── Convenience bundle passed to AI call functions ────────────────────────────
# NOTE: _ModelCfg resolves api_key live from the environment at every call.
# This means setting DEEPSEEK_API_KEY after import (e.g. via PowerShell / xlwings)
# still works — the key is never captured as a static empty string at import time.
class _ModelCfg(dict):
    """Dict-like config that reads api_key fresh from env on every access."""
    def __getitem__(self, key):
        if key == "api_key":
            return os.getenv("DEEPSEEK_API_KEY", "") or super().__getitem__(key)
        return super().__getitem__(key)

    def get(self, key, default=None):
        if key == "api_key":
            return os.getenv("DEEPSEEK_API_KEY", "") or super().get(key, default)
        return super().get(key, default)


MODEL_CFG: dict = _ModelCfg({
    "api_key": DEEPSEEK_API_KEY,   # fallback; live env var always takes priority
    "model":   DEEPSEEK_MODEL,
})

# ── File management ───────────────────────────────────────────────────────────
FILE_RETENTION_DAYS: int = 7          # Auto-delete versioned outputs older than this
LARGE_FILE_BYTES:    int = 100 * 1024 * 1024  # Warn if source file exceeds 100 MB