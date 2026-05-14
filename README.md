# Payment Reconciliation — ERP Invoices × Payment Gateway Settlements (with LLM Fallback)

Automated reconciliation of invoices from any ERP or accounting system against settlement records from any payment gateway or channel — using a three-tier matching strategy: exact reference matching → fuzzy name + amount matching → LLM fallback for ambiguous cases. Results are written to a colour-coded Excel workbook.

The included example uses Odoo as the ERP and Stripe as the payment gateway. These are interchangeable: the matching engine works against any system that can export CSV data, including NETS, PayNow, GrabPay, PayPal, Adyen, Shopify Payments, or bank statement files.

---

## Quick Start

```bash
pip install pandas rapidfuzz langchain-core langchain-openai openpyxl python-dotenv

# Add your LLM API key to .env (example for DashScope/Qwen)
echo DASHSCOPE_API_KEY=sk-... > .env

python reconcile.py
# Output → output/reconciliation_results.xlsx
```

---

## How It Works

### Input Files

| File | Description |
|---|---|
| `data/mock_odoo_invoices.csv` | Exported from Odoo (`account.move`) — invoice number, partner name, amount, currency, payment reference |
| `data/mock_stripe_payouts.csv` | Downloaded from Stripe Dashboard — charge ID, amount, fee, net, description, customer name |

### Three-Tier Matching Strategy

| Priority | Method | Trigger | Confidence |
|---|---|---|---|
| 1 | **Exact Reference** | Odoo `payment_reference` found inside Stripe `description` (normalised) | High |
| 2 | **Fuzzy Name + Amount** | Amount within tolerance AND customer name similarity ≥ threshold | Medium |
| 3 | **LLM Fallback** | All remaining unmatched rows sent to a chat model | High / Medium / Low |

### Output Workbook (`output/reconciliation_results.xlsx`)

| Sheet | Contents |
|---|---|
| `Matched` | Confirmed pairs — match method, confidence (colour-coded green/amber/red), amount diff |
| `Unmatched_Odoo` | Odoo invoices with no Stripe counterpart |
| `Unmatched_Stripe` | Stripe charges with no Odoo counterpart |
| `Summary` | Counts, totals, match rate, breakdown by method |

---

## Configuration

All knobs live at the top of `reconcile.py` — no config files to hunt for.

```python
NAME_FUZZY_THRESHOLD = 70    # name similarity 0-100; lower = more permissive
AMOUNT_TOLERANCE     = 0.50  # absolute currency units; handles FX rounding

USE_LLM      = True
LLM_PROVIDER = "openai_compatible"
LLM_MODEL    = "qwen3.6-plus-2026-04-02"
LLM_API_KEY  = os.environ.get("DASHSCOPE_API_KEY")
LLM_API_BASE = "https://dashscope-intl.aliyuncs.com/compatible-mode/v1"
```

### Supported LLM Providers

Any service that exposes an OpenAI-compatible REST endpoint works out of the box.

| Provider | `LLM_PROVIDER` | Example `LLM_MODEL` | Env var |
|---|---|---|---|
| OpenAI | `openai_compatible` | `gpt-4o` | `OPENAI_API_KEY` |
| DashScope / Qwen | `openai_compatible` | `qwen3.6-plus-...` | `DASHSCOPE_API_KEY` |
| Groq | `openai_compatible` | `llama3-70b-8192` | `GROQ_API_KEY` |
| Ollama (local) | `openai_compatible` | `llama3` | _(none)_ |
| Anthropic Claude | `anthropic` | `claude-opus-4-6` | `ANTHROPIC_API_KEY` |
| Google Gemini | `google` | `gemini-1.5-pro` | `GOOGLE_API_KEY` |

Set `USE_LLM = False` to skip the LLM step entirely — no API key required.

---

## Benefits

### Backend-System-Agnostic
The reconciliation logic is completely decoupled from any specific ERP or payment platform. The script reads plain CSV files — the same format Odoo, QuickBooks, Xero, and most ERPs export natively. Swapping Odoo for another system means only changing the column names in `load_data()`.

### Payment-Gateway-Agnostic
The matching engine works on normalised fields (amount, currency, reference string, customer name). Replacing Stripe with Adyen, PayPal, or a NETS terminal export requires only a new CSV loader — the three-tier matching logic is unchanged.

### LLM-Provider-Agnostic
All LLM calls go through LangChain's provider abstraction. Switching from Qwen to Claude to a local Ollama model is a three-line config change with no logic changes anywhere else in the script.

### Cost-Effective
- No commercial reconciliation SaaS subscription needed (enterprise tools cost USD 20k–200k+ per year).
- The LLM fallback fires only for rows that cannot be resolved by the two deterministic tiers, keeping token usage and API costs minimal.
- Running fully locally with Ollama incurs zero API cost.

### Auditable and Transparent
Every matched row records the exact method used (`Exact Reference`, `Fuzzy Name + Amount`, or `LLM — provider/model`) and a confidence level. Reviewers can filter the Excel workbook by confidence to focus human attention on uncertain matches.

### Easy to Extend
Single-file Python script (~520 lines). Adding a new matching tier, a new data source, or a new output format is straightforward without navigating a framework or microservice boundary.

### Handles Real-World Reference Noise
The normalisation step strips punctuation, spaces, and casing before comparing references — so `ACM-2024-001`, `ACM 2024 001`, and `acm2024001` all match. Token-set fuzzy ratio handles customer name variations like `"Bright Solutions"` vs `"Bright Solutions Pte Ltd"`.

---

## Challenges and Solutions

### 1. Fees Deducted Before Settlement
**Challenge:** The amount deposited to the bank account is `gross − fee`, not the invoice amount. A naive amount comparison will fail every time.

**Current behaviour:** The script matches on the gross `amount` column (before fee deduction), which Stripe reports separately. The `stripe_fee` and `stripe_net` columns are surfaced in the output for accounting.

**Solution / Improvement:** Add an optional `MATCH_ON_NET = True` flag that falls back to net-amount matching when gross matching fails. Record the fee as a journal line in Odoo at write-back time.

---

### 2. Batch Settlements
**Challenge:** A single bank deposit can cover dozens of individual transactions grouped into one payout. Standard one-to-one matching breaks down.

**Solution / Improvement:** Implement a one-to-many matching tier: when a Stripe payout `id` represents a batch, expand it into its constituent charges via the Stripe API (or a pre-fetched charges export) and match each charge individually. Aggregate unmatched charges back to the batch level for manual review.

---

### 3. Settlement Timing Delays
**Challenge:** Stripe settles T+1 to T+3; NETS can be T+1; PayPal up to T+5. Date mismatches cause false negatives in any date-restricted matching.

**Current behaviour:** The script does not filter by date, so timing delays do not cause missed matches.

**Solution / Improvement:** Add a `DATE_TOLERANCE_DAYS` parameter per source. Use it as a soft signal (boost score when dates are close) rather than a hard filter, so delayed settlements are still matched rather than dropped.

---

### 4. Currency and FX Differences
**Challenge:** A customer pays in USD; the merchant receives SGD after FX conversion. The invoice amount and the settlement amount are in different currencies and values.

**Current behaviour:** Currency must match exactly (`inv["currency"] != chg["currency"]` skips the pair).

**Solution / Improvement:** Add an FX lookup step — fetch the exchange rate for the transaction date from a free API (e.g., Open Exchange Rates) and normalise both amounts to a base currency before comparison. Flag FX-converted matches with a dedicated confidence level.

---

### 5. Reference Mismatches and Formatting Inconsistencies
**Challenge:** Payment references are entered differently across systems — `CNP-2024-003` in Odoo may appear as `Chen Partners INV CNP2024003` in Stripe's description field.

**Current behaviour:** `normalise_ref()` strips punctuation and spaces, and `ref_in_description()` checks for substring containment. The LLM fallback handles cases that survive both filters.

**Solution / Improvement:** Add Jaro-Winkler similarity as an additional signal alongside token-set ratio. Precompute a reference index with multiple normalised representations (numeric-only, alphanumeric-only, sorted tokens) to widen the match surface before calling the LLM.

---

### 6. Chargebacks and Refunds
**Challenge:** Chargebacks and refunds appear as separate negative-amount credits in the Stripe export. They need to be matched back to the original invoice and recorded as reversals, not new payments.

**Solution / Improvement:** Add a pre-processing step that identifies rows where `type == "refund"` or `amount < 0`, routes them through a separate refund-matching pipeline, and records them against the original matched invoice rather than as unmatched positives.

---

## Sample Results (Mock Data)

Running against the 12-invoice / 13-charge mock dataset:

| Metric | Value |
|---|---|
| Odoo invoices | 12 |
| Stripe charges | 13 |
| Matched (Exact Reference) | 9 |
| Matched (Fuzzy Name + Amount) | 1 |
| Matched (LLM fallback) | 1 |
| Unmatched Odoo | 1 (`INV/2024/0012` — reference `LMN-2024-012` normalises to `LMN2024012`, which matches Stripe `ch_012` `LMN2024012` via exact ref; if amount differs it falls to LLM) |
| Unmatched Stripe | 1 (`ch_013` — `UNKNOWN-REF-999`, no plausible Odoo match) |
| Match rate | ~92% |

---

## Project Structure

```
payment-reconciliation/
├── reconcile.py                  # Main script — all logic in one file
├── .env                          # API keys (not committed)
├── data/
│   ├── mock_odoo_invoices.csv    # Sample Odoo export
│   └── mock_stripe_payouts.csv   # Sample Stripe export
├── output/
│   └── reconciliation_results.xlsx
└── session-history/              # Research notes and design decisions
```

---

## Roadmap

- [ ] Odoo XML-RPC write-back — post matched payments and update `payment_state` automatically
- [ ] Multi-source ingestion — NETS, PayPal, Adyen, Shopify normaliser adapters
- [ ] Batch settlement expansion via Stripe Charges API
- [ ] FX-aware amount normalisation
- [ ] Streamlit or Flask UI for manual review of low-confidence matches
- [ ] Scheduled runs via cron with email/Slack summary
