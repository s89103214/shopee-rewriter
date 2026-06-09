# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A Streamlit web app for batch-rewriting Shopee (蝦皮) product titles into multiple
differentiated "store group" (店群) versions for SEO. Staff upload Shopee's exported
Excel, pick which store versions to generate (B/C/D/E stores — the original is "A店"),
and the app calls an LLM to rewrite each title's keywords, then exports a new Excel that
preserves the original file's formatting. Code, comments, and prompts are in Traditional
Chinese.

## Running

```bash
pip install -r requirements.txt
streamlit run app.py
```

There is no test suite, linter, or build step.

### Required secrets / env vars

Read via Streamlit Cloud `st.secrets` first, then `.env` (python-dotenv) as fallback:

- `QWEN_API_KEY` — Alibaba DashScope key. The OpenAI client is pointed at
  `https://dashscope-intl.aliyuncs.com/compatible-mode/v1` and uses model `qwen-plus`.
  Despite `openai` being the SDK, **this app talks to Qwen, not OpenAI.**
- `APP_PASSWORD` — gate for the Streamlit UI (defaults to `mary8888` if unset).

## Architecture

Three modules, no packages:

- **`app.py`** — Streamlit UI plus all Excel I/O. Drives the per-store rewrite loop.
- **`rewriter.py`** — the rewrite pipeline and the single LLM call.
- **`config.py`** — all keyword data: gift-word pools, gender/category detection
  signal lists, per-category search-dimension hints, and the platform rule prompts.

### Excel I/O is raw XML, by design

`app.py` does **not** use openpyxl for reading/writing despite it being in
`requirements.txt`. It unzips the `.xlsx` and parses `xl/sharedStrings.xml` and
`xl/worksheets/sheet1.xml` directly with `xml.etree.ElementTree`, specifically to
avoid openpyxl compatibility problems with Shopee's exports. When touching Excel code:

- Reading (`read_shopee_excel`) skips rows < 7 (header rows) and maps columns
  **A = product_id, B = sku, C = title**.
- Writing (`build_output_excel`) preserves the original file byte-for-byte except for
  two files: it **appends** new titles to the shared-strings table and only rewrites the
  `<v>` index of each row's C cell to point at the new string. Do not rewrite cells
  inline or regenerate the workbook — that would lose Shopee's formatting.

### Rewrite pipeline (`rewriter.py`)

`rewrite_title(title, store_label, history, platform)` runs this sequence:

1. `split_trailing_code` — peel off a trailing model number (e.g. `... 1234`) so the LLM
   never rewrites it; it's reattached verbatim at the end.
2. `build_rewrite_prompt` — detects gender (`detect_gender`) and category
   (`detect_category`) from the title, picks 1–2 gift words from the matching pool
   (`pick_gifts` → `get_gift_pool`), injects category search-dimension hints, and adds a
   **dedup block from `history`** so each store's secondary keywords differ from prior
   stores' output.
3. One `qwen-plus` chat call.
4. `clean_ai_result` → `ensure_gifts` (forces exactly 1–2 gift words) →
   `trim_to_limit` (enforces char cap, protecting gift words via `ALL_GIFT_WORDS`) →
   `rev6` (reverses the first 6 tokens to differentiate from A店) → reattach trailing code.

The first 6 keywords are intentionally preserved (only reordered) across all store
versions; only word 7+ is substituted. `history` is accumulated across stores in
`app.py`'s loop and passed back in to enforce cross-store deduplication.

### Platform rules

`platform` is `shopee` or `momo`, selecting `SHOPEE_RULE` (exact match, 60-char cap) or
`MOMO_RULE` (fuzzy match, 50-char cap) from `config.py`. The char caps are reduced by the
length of any trailing model code. These rule strings are prompt text — editing them
changes LLM behavior directly.

## Conventions

- `config.py` and `rewriter.py` are ports kept **in sync with
  `keyword-rewriter五家店.html`** (a standalone HTML version; see the dated header
  comments). Keep detection signals, gift pools, and rules aligned with that source when
  changing rewrite behavior.
- Adding a product category means updating, in `config.py`: `CAT_SIGNALS` (detection),
  optionally `CAT_GIFT` (category-specific gift pool, keyed by gender or by platform),
  and `CAT_KW_HINTS` (search-dimension hints). `ALL_GIFT_WORDS` is auto-derived from the
  pools — don't hardcode it.
