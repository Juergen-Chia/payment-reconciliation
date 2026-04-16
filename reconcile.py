"""
Payment Reconciliation: Odoo Invoices vs Stripe Payouts
--------------------------------------------------------
Reads:
  - data/mock_odoo_invoices.csv  (exported from Odoo)
  - data/mock_stripe_payouts.csv (downloaded from Stripe dashboard)

Matching strategy (in order):
  1. Exact reference match  — Stripe description contains Odoo payment_reference
  2. Amount + customer name fuzzy match — same amount, name similarity >= threshold
  3. LLM fallback           — for ambiguous rows that pass neither exact nor fuzzy

Writes:
  - output/reconciliation_results.xlsx
      Sheet "Matched"          — confirmed pairs (method used + confidence)
      Sheet "Unmatched_Odoo"   — Odoo invoices with no Stripe match
      Sheet "Unmatched_Stripe" — Stripe charges with no Odoo match
      Sheet "Summary"          — counts and totals

LLM provider is configured via the three variables LLM_PROVIDER, LLM_MODEL, and
LLM_API_BASE in the Configuration section below.  All providers are accessed
through LangChain, so switching is a matter of changing those variables and
installing the matching langchain-* package — no logic changes required.

  LLM_PROVIDER        | LLM_MODEL example              | Package              | Key env var
  --------------------|--------------------------------|----------------------|---------------------
  "openai_compatible" | "gpt-4o"                       | langchain-openai     | OPENAI_API_KEY
  "openai_compatible" | "qwen-flash"  (+ API base)     | langchain-openai     | DASHSCOPE_API_KEY
  "openai_compatible" | "llama3"      (+ API base)     | langchain-openai     | (none for Ollama)
  "openai_compatible" | "llama3-70b"  (+ API base)     | langchain-openai     | GROQ_API_KEY
  "anthropic"         | "claude-opus-4-6"              | langchain-anthropic  | ANTHROPIC_API_KEY
  "google"            | "gemini-1.5-pro"               | langchain-google-... | GOOGLE_API_KEY

Any service that exposes an OpenAI-compatible REST endpoint (DashScope/Qwen,
Ollama, Groq, Together AI, LM Studio, OpenRouter, Azure OpenAI …) works with
LLM_PROVIDER = "openai_compatible" by pointing LLM_API_BASE at its base URL.
"""

import os
import re
import json
import textwrap
from datetime import datetime

from dotenv import load_dotenv
load_dotenv()  # loads .env from the current folder automatically

import pandas as pd
from rapidfuzz import fuzz
from langchain_core.prompts import PromptTemplate
from langchain_core.output_parsers import StrOutputParser
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# ── Configuration ────────────────────────────────────────────────────────────

ODOO_CSV   = "data/mock_odoo_invoices.csv"
STRIPE_CSV = "data/mock_stripe_payouts.csv"
OUTPUT_XLS = "output/reconciliation_results.xlsx"

# Fuzzy name similarity threshold (0-100). Lower = more permissive.
NAME_FUZZY_THRESHOLD = 70

# Amount tolerance in absolute currency units (e.g. SGD 0.50).
# Handles minor FX rounding; set to 0 for exact amount matching.
AMOUNT_TOLERANCE = 0.50

# ── LLM Configuration ────────────────────────────────────────────────────────
# Set USE_LLM = False to skip the LLM step entirely (no API key needed).
#
# LLM_PROVIDER  — which LangChain integration to use (see table in docstring)
# LLM_MODEL     — model name understood by that provider
# LLM_API_KEY   — API key; read from an env var so it never appears in source
# LLM_API_BASE  — custom endpoint URL; required for non-default OpenAI-compatible
#                 hosts (Qwen, Ollama, Groq, …); leave as None for vanilla OpenAI

USE_LLM      = True
LLM_PROVIDER = "openai_compatible"
LLM_MODEL    = "qwen3.6-plus-2026-04-02"
LLM_API_KEY  = os.environ.get("DASHSCOPE_API_KEY")
LLM_API_BASE = "https://dashscope-intl.aliyuncs.com/compatible-mode/v1"

# Other ready-to-paste examples — uncomment the block you want:

# -- OpenAI -------------------------------------------------------------------
# LLM_PROVIDER = "openai_compatible"
# LLM_MODEL    = "gpt-4o"
# LLM_API_KEY  = os.environ.get("OPENAI_API_KEY")
# LLM_API_BASE = None

# -- Anthropic Claude ---------------------------------------------------------
# LLM_PROVIDER = "anthropic"
# LLM_MODEL    = "claude-opus-4-6"
# LLM_API_KEY  = os.environ.get("ANTHROPIC_API_KEY")
# LLM_API_BASE = None   # (ignored for this provider)

# -- Google Gemini ------------------------------------------------------------
# LLM_PROVIDER = "google"
# LLM_MODEL    = "gemini-1.5-pro"
# LLM_API_KEY  = os.environ.get("GOOGLE_API_KEY")
# LLM_API_BASE = None   # (ignored for this provider)

# -- Groq (OpenAI-compatible) -------------------------------------------------
# LLM_PROVIDER = "openai_compatible"
# LLM_MODEL    = "llama3-70b-8192"
# LLM_API_KEY  = os.environ.get("GROQ_API_KEY")
# LLM_API_BASE = "https://api.groq.com/openai/v1"

# -- Ollama local (no key needed) ---------------------------------------------
# LLM_PROVIDER = "openai_compatible"
# LLM_MODEL    = "llama3"
# LLM_API_KEY  = "ollama"   # placeholder; Ollama ignores the key
# LLM_API_BASE = "http://localhost:11434/v1"

# ── LLM Factory ──────────────────────────────────────────────────────────────

def build_llm():
    """
    Return a LangChain chat model instance for the configured provider.
    Imports are deferred so you only need to install the package that matches
    your chosen provider.
    """
    if LLM_PROVIDER == "openai_compatible":
        from langchain_openai import ChatOpenAI
        kwargs = dict(model=LLM_MODEL, openai_api_key=LLM_API_KEY)
        if LLM_API_BASE:
            kwargs["openai_api_base"] = LLM_API_BASE
        return ChatOpenAI(**kwargs)

    # elif LLM_PROVIDER == "anthropic":
    #     from langchain_anthropic import ChatAnthropic
    #     return ChatAnthropic(model=LLM_MODEL, anthropic_api_key=LLM_API_KEY)

    # elif LLM_PROVIDER == "google":
    #     from langchain_google_genai import ChatGoogleGenerativeAI
    #     return ChatGoogleGenerativeAI(model=LLM_MODEL, google_api_key=LLM_API_KEY)

    else:
        raise ValueError(
            f"Unknown LLM_PROVIDER: {LLM_PROVIDER!r}. "
            "Choose 'openai_compatible', 'anthropic', or 'google'."
        )


# ── Load Data ────────────────────────────────────────────────────────────────

def load_data():
    odoo   = pd.read_csv(ODOO_CSV,   dtype=str)
    stripe = pd.read_csv(STRIPE_CSV, dtype=str)

    odoo["amount_total"] = odoo["amount_total"].astype(float)
    stripe["amount"]     = stripe["amount"].astype(float)
    stripe["fee"]        = stripe["fee"].astype(float)
    stripe["net"]        = stripe["net"].astype(float)

    odoo["currency"]   = odoo["currency"].str.upper()
    stripe["currency"] = stripe["currency"].str.upper()

    return odoo, stripe


# ── Matching Helpers ─────────────────────────────────────────────────────────

def normalise_ref(text: str) -> str:
    """Strip punctuation and uppercase for loose reference comparison."""
    return re.sub(r"[\s\-/]", "", str(text)).upper()


def ref_in_description(odoo_ref: str, stripe_desc: str) -> bool:
    """True when the Odoo payment_reference appears inside the Stripe description."""
    return normalise_ref(odoo_ref) in normalise_ref(stripe_desc)


def amounts_match(odoo_amount: float, stripe_amount: float) -> bool:
    return abs(odoo_amount - stripe_amount) <= AMOUNT_TOLERANCE


def name_similarity(odoo_name: str, stripe_name: str) -> int:
    """Token-set ratio handles word-order differences and extra words."""
    return fuzz.token_set_ratio(str(odoo_name).lower(), str(stripe_name).lower())


# ── LLM Fallback ─────────────────────────────────────────────────────────────

# PromptTemplate defined once; the chain is built lazily in llm_match_batch.
_RECON_PROMPT = PromptTemplate.from_template("{prompt_text}")


def llm_match_batch(unmatched_odoo: pd.DataFrame, unmatched_stripe: pd.DataFrame) -> list[dict]:
    """
    Ask the configured LLM to decide which (if any) Odoo invoices match which
    Stripe charges from the remaining unmatched rows.

    Follows the LangChain LCEL pattern:
        prompt | chat_model | output_parser

    Returns a list of dicts:
      [{"odoo_invoice": "INV/2024/00XX", "stripe_id": "ch_XXX",
        "confidence": "high|medium|low|none", "reason": "..."}]
    """
    if unmatched_odoo.empty or unmatched_stripe.empty:
        return []

    odoo_records = unmatched_odoo[
        ["invoice_number", "partner_name", "amount_total", "currency", "payment_reference"]
    ].to_dict(orient="records")

    stripe_records = unmatched_stripe[
        ["id", "customer_name", "amount", "currency", "description"]
    ].to_dict(orient="records")

    prompt_text = textwrap.dedent(f"""
        You are a payment reconciliation assistant.

        Below are unmatched Odoo invoices and unmatched Stripe charges.
        Your task is to find which Stripe charge (if any) corresponds to each Odoo invoice.

        Matching signals to use:
        - Payment reference appearing (even partially or reformatted) in the Stripe description
        - Customer name similarity (despite abbreviations or slight differences)
        - Exact amount match in the same currency
        - Date proximity (not shown here — treat as a weak signal only)

        IMPORTANT rules:
        - Only match if you are reasonably confident.
        - A Stripe charge can match at most ONE invoice.
        - If no match exists for an invoice, set stripe_id to null and confidence to "none".
        - Confidence levels: "high" (strong reference + amount match), "medium" (name + amount),
          "low" (weak signals only), "none" (no plausible match).

        Odoo invoices (unmatched):
        {json.dumps(odoo_records, indent=2)}

        Stripe charges (unmatched):
        {json.dumps(stripe_records, indent=2)}

        Respond with ONLY a JSON array, no markdown, no explanation outside the JSON.
        Schema per element:
        {{
          "odoo_invoice": "<invoice_number>",
          "stripe_id": "<stripe id or null>",
          "confidence": "high|medium|low|none",
          "reason": "<one sentence>"
        }}
    """).strip()

    chat  = build_llm()
    chain = _RECON_PROMPT | chat | StrOutputParser()
    raw   = chain.invoke({"prompt_text": prompt_text})

    # Strip optional ```json ... ``` fences some models add
    raw = re.sub(r"^```json\s*", "", raw.strip())
    raw = re.sub(r"\s*```$", "", raw)

    return json.loads(raw)


# ── Core Reconciliation ───────────────────────────────────────────────────────

def reconcile(odoo: pd.DataFrame, stripe: pd.DataFrame):
    matched_rows       = []
    used_stripe_ids    = set()
    unmatched_odoo_idx = []

    for _, inv in odoo.iterrows():
        best = None

        for _, chg in stripe.iterrows():
            if chg["id"] in used_stripe_ids:
                continue
            if inv["currency"] != chg["currency"]:
                continue

            # ── Step 1: Exact reference match ─────────────────────────────
            if ref_in_description(inv["payment_reference"], chg["description"]):
                if amounts_match(inv["amount_total"], chg["amount"]):
                    best = {"method": "Exact Reference", "confidence": "High",
                            "stripe_row": chg, "score": 100}
                    break  # perfect — stop looking
                else:
                    best = {"method": "Ref Match / Amount Mismatch",
                            "confidence": "Low", "stripe_row": chg, "score": 60}

            # ── Step 2: Fuzzy name + amount ───────────────────────────────
            elif amounts_match(inv["amount_total"], chg["amount"]):
                sim = name_similarity(inv["partner_name"], chg["customer_name"])
                if sim >= NAME_FUZZY_THRESHOLD:
                    candidate = {"method": "Fuzzy Name + Amount",
                                 "confidence": "Medium", "stripe_row": chg, "score": sim}
                    if best is None or candidate["score"] > best["score"]:
                        best = candidate

        if best:
            used_stripe_ids.add(best["stripe_row"]["id"])
            matched_rows.append({
                "odoo_invoice":       inv["invoice_number"],
                "odoo_partner":       inv["partner_name"],
                "odoo_amount":        inv["amount_total"],
                "odoo_currency":      inv["currency"],
                "odoo_reference":     inv["payment_reference"],
                "odoo_payment_state": inv["payment_state"],
                "stripe_id":          best["stripe_row"]["id"],
                "stripe_date":        best["stripe_row"]["created"],
                "stripe_amount":      best["stripe_row"]["amount"],
                "stripe_fee":         best["stripe_row"]["fee"],
                "stripe_net":         best["stripe_row"]["net"],
                "stripe_description": best["stripe_row"]["description"],
                "stripe_customer":    best["stripe_row"]["customer_name"],
                "match_method":       best["method"],
                "match_confidence":   best["confidence"],
                "amount_diff":        round(inv["amount_total"] - best["stripe_row"]["amount"], 2),
            })
        else:
            unmatched_odoo_idx.append(inv.name)

    unmatched_stripe = stripe[~stripe["id"].isin(used_stripe_ids)].copy()
    unmatched_odoo   = odoo.loc[unmatched_odoo_idx].copy()

    # ── Step 3: LLM fallback for remaining unmatched ──────────────────────
    llm_results = []
    if USE_LLM and not unmatched_odoo.empty:
        print(f"\n[LLM] Sending {len(unmatched_odoo)} unmatched Odoo invoices "
              f"and {len(unmatched_stripe)} Stripe charges to "
              f"{LLM_PROVIDER}/{LLM_MODEL}...")
        try:
            llm_results = llm_match_batch(unmatched_odoo, unmatched_stripe)
        except Exception as exc:
            print(f"[LLM] Warning: call failed — {exc}")

    llm_matched_odoo = set()
    llm_matched_str  = set()

    for result in llm_results:
        if result["confidence"] == "none" or result["stripe_id"] is None:
            continue
        odoo_inv  = result["odoo_invoice"]
        stripe_id = result["stripe_id"]

        odoo_row   = unmatched_odoo[unmatched_odoo["invoice_number"] == odoo_inv]
        stripe_row = unmatched_stripe[unmatched_stripe["id"] == stripe_id]
        if odoo_row.empty or stripe_row.empty:
            continue  # guard against hallucinated IDs

        inv = odoo_row.iloc[0]
        chg = stripe_row.iloc[0]
        conf = result["confidence"].title()

        matched_rows.append({
            "odoo_invoice":       inv["invoice_number"],
            "odoo_partner":       inv["partner_name"],
            "odoo_amount":        inv["amount_total"],
            "odoo_currency":      inv["currency"],
            "odoo_reference":     inv["payment_reference"],
            "odoo_payment_state": inv["payment_state"],
            "stripe_id":          chg["id"],
            "stripe_date":        chg["created"],
            "stripe_amount":      chg["amount"],
            "stripe_fee":         chg["fee"],
            "stripe_net":         chg["net"],
            "stripe_description": chg["description"],
            "stripe_customer":    chg["customer_name"],
            "match_method":       f"LLM — {LLM_PROVIDER}/{LLM_MODEL}",
            "match_confidence":   conf,
            "amount_diff":        round(inv["amount_total"] - chg["amount"], 2),
        })
        llm_matched_odoo.add(odoo_inv)
        llm_matched_str.add(stripe_id)

    unmatched_odoo   = unmatched_odoo[~unmatched_odoo["invoice_number"].isin(llm_matched_odoo)]
    unmatched_stripe = unmatched_stripe[~unmatched_stripe["id"].isin(llm_matched_str)]

    return pd.DataFrame(matched_rows), unmatched_odoo, unmatched_stripe


# ── Excel Output ──────────────────────────────────────────────────────────────

CONFIDENCE_COLOURS = {
    "High":   "C6EFCE",  # green
    "Medium": "FFEB9C",  # amber
    "Low":    "FFC7CE",  # red
}


def style_header(ws):
    fill = PatternFill("solid", fgColor="1F4E79")
    font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center")


def autofit_columns(ws):
    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 50)


def write_excel(matched, unmatched_odoo, unmatched_stripe, odoo, stripe):
    os.makedirs("output", exist_ok=True)

    with pd.ExcelWriter(OUTPUT_XLS, engine="openpyxl") as writer:

        # ── Sheet 1: Matched ──────────────────────────────────────────────
        matched.to_excel(writer, sheet_name="Matched", index=False)
        ws_m = writer.sheets["Matched"]
        style_header(ws_m)
        conf_col = matched.columns.get_loc("match_confidence")
        for row in ws_m.iter_rows(min_row=2, max_row=ws_m.max_row):
            colour = CONFIDENCE_COLOURS.get(row[conf_col].value or "", "FFFFFF")
            fill   = PatternFill("solid", fgColor=colour)
            for cell in row:
                cell.fill = fill
        autofit_columns(ws_m)

        # ── Sheet 2: Unmatched Odoo ───────────────────────────────────────
        if not unmatched_odoo.empty:
            unmatched_odoo.to_excel(writer, sheet_name="Unmatched_Odoo", index=False)
            ws_uo = writer.sheets["Unmatched_Odoo"]
            style_header(ws_uo)
            for row in ws_uo.iter_rows(min_row=2, max_row=ws_uo.max_row):
                for cell in row:
                    cell.fill = PatternFill("solid", fgColor="FCE4D6")
            autofit_columns(ws_uo)

        # ── Sheet 3: Unmatched Stripe ─────────────────────────────────────
        if not unmatched_stripe.empty:
            unmatched_stripe.to_excel(writer, sheet_name="Unmatched_Stripe", index=False)
            ws_us = writer.sheets["Unmatched_Stripe"]
            style_header(ws_us)
            for row in ws_us.iter_rows(min_row=2, max_row=ws_us.max_row):
                for cell in row:
                    cell.fill = PatternFill("solid", fgColor="FCE4D6")
            autofit_columns(ws_us)

        # ── Sheet 4: Summary ──────────────────────────────────────────────
        total_odoo_amt    = odoo["amount_total"].sum()
        total_stripe_amt  = stripe["amount"].sum()
        total_stripe_fees = stripe["fee"].sum()
        matched_amt       = matched["odoo_amount"].sum()       if not matched.empty        else 0.0
        unmatched_oo_amt  = unmatched_odoo["amount_total"].sum() if not unmatched_odoo.empty  else 0.0
        unmatched_st_amt  = unmatched_stripe["amount"].sum()  if not unmatched_stripe.empty else 0.0

        by_method = (
            matched.groupby("match_method")["odoo_amount"]
                   .agg(count="count", total="sum")
                   .reset_index()
            if not matched.empty else pd.DataFrame()
        )

        llm_label = f"{LLM_PROVIDER}/{LLM_MODEL}" if USE_LLM else "disabled"
        summary_rows = [
            ["Run date",  datetime.now().strftime("%Y-%m-%d %H:%M")],
            ["LLM used",  llm_label],
            [],
            ["── Odoo Invoices ──", ""],
            ["Total invoices",             len(odoo)],
            ["Total invoice amount (SGD)", f"{total_odoo_amt:,.2f}"],
            [],
            ["── Stripe Charges ──", ""],
            ["Total charges",              len(stripe)],
            ["Total charge amount (SGD)",  f"{total_stripe_amt:,.2f}"],
            ["Total Stripe fees (SGD)",    f"{total_stripe_fees:,.2f}"],
            [],
            ["── Reconciliation Results ──", ""],
            ["Matched pairs",               len(matched)],
            ["Matched amount (SGD)",        f"{matched_amt:,.2f}"],
            ["Unmatched Odoo invoices",     len(unmatched_odoo)],
            ["Unmatched Odoo amount (SGD)", f"{unmatched_oo_amt:,.2f}"],
            ["Unmatched Stripe charges",    len(unmatched_stripe)],
            ["Unmatched Stripe amount (SGD)", f"{unmatched_st_amt:,.2f}"],
            ["Match rate (by count)",       f"{len(matched)/len(odoo)*100:.1f}%"],
            [],
            ["── Match Method Breakdown ──", "Count", "Total Amount"],
        ]
        for _, mrow in by_method.iterrows():
            summary_rows.append([mrow["match_method"], mrow["count"], f"{mrow['total']:,.2f}"])

        summary_df = pd.DataFrame(summary_rows)
        summary_df.to_excel(writer, sheet_name="Summary", index=False, header=False)
        ws_sum = writer.sheets["Summary"]
        for row in ws_sum.iter_rows():
            for cell in row:
                if str(cell.value or "").startswith("──"):
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill("solid", fgColor="D9E1F2")
        autofit_columns(ws_sum)


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    print("Loading data...")
    odoo, stripe = load_data()
    print(f"  Odoo invoices : {len(odoo)}")
    print(f"  Stripe charges: {len(stripe)}")

    print("\nRunning reconciliation...")
    matched, unmatched_odoo, unmatched_stripe = reconcile(odoo, stripe)

    print(f"\nResults:")
    print(f"  Matched         : {len(matched)}")
    print(f"  Unmatched Odoo  : {len(unmatched_odoo)}")
    print(f"  Unmatched Stripe: {len(unmatched_stripe)}")

    if not matched.empty:
        for method, count in matched["match_method"].value_counts().items():
            print(f"    [{method}] {count} match(es)")

    print(f"\nWriting output to {OUTPUT_XLS}...")
    write_excel(matched, unmatched_odoo, unmatched_stripe, odoo, stripe)
    print("Done.")


if __name__ == "__main__":
    main()
