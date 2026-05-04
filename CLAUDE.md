# Financial Dashboard

Combined Voice + SMS financial dashboard. Outputs a multi-sheet Excel workbook (not HTML). Queries Supabase for both channels' call metrics and LLM token costs, computes per-company P&L, and optionally reconciles against OpenAI/Anthropic provider APIs.

## Pipeline

`fetch-financial-data.py` queries Supabase (Voice + SMS) + optional provider APIs → `data/financial-data.json` → `generate-financial.py` writes `output/HOAi_Financial_Dashboard.xlsx` (7 sheets).

## Commands

```bash
# Full refresh:
npm run financial
# Or step by step:
python financial-dashboard/fetch-financial-data.py
python financial-dashboard/fetch-financial-data.py --months 3   # Custom lookback
python financial-dashboard/generate-financial.py
# Open in Excel:
start financial-dashboard/output/HOAi_Financial_Dashboard.xlsx
```

## Key Files

| File | Role |
|------|------|
| `fetch-financial-data.py` | CLI with `--start`, `--end`, `--months` flags. 10 data blocks: Voice metrics (A), Voice LLM costs (B), Vapi infra (C, graceful skip), Voice P&L (D), SMS metrics (E), SMS LLM costs (F), SMS P&L (G), Combined P&L (H), LLM reconciliation (I, optional), Daily trends (J) |
| `generate-financial.py` | Reads JSON, writes 7-sheet Excel (openpyxl): Executive Summary, Voice P&L, SMS P&L, COGS Deep Dive, LLM Reconciliation, What-If, Daily Ops |
| `financial-config.json` | Voice packages, SMS pricing tiers, SMS COGS constants, benchmarks, volume scenarios, test companies |
| `provider_apis.py` | OpenAI + Anthropic usage API clients. Returns None when env vars not set |
| `pricing-analysis.py` | Standalone pricing analysis: segments Voice calls by duration bucket, generates Excel with billing impact |
| `setup-scheduler.ps1` | Windows Task Scheduler: every 30 min, 7 AM–8 PM |

## Config

`financial-config.json` — Voice packages (Starter/Professional/Enterprise), SMS pricing tiers, SMS COGS constants, benchmarks, volume scenarios, test companies.

## Data Paths

| Path | Contents |
|------|----------|
| `data/financial-data.json` | Generated payload (gitignored) |
| `output/HOAi_Financial_Dashboard.xlsx` | Generated workbook (gitignored) |

## Dependencies

- `supabase/queries/sms_token_analysis.py` — channel-agnostic: `get_token_cost_analysis(channel='voice')` returns Voice LLM costs, `get_token_cost_analysis(channel='sms')` returns SMS
- `supabase/queries/call_logs.py` — `_channel_clause(channel='voice')` matches `(channel IS NULL OR channel != 'sms')`
- Optional: `OPENAI_API_KEY`, `ANTHROPIC_API_KEY` env vars for LLM reconciliation
