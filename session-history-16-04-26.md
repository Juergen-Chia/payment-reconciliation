# Session History — 2026-04-16

Source file discussed: `d:\00-CODES\payment-reconciliation\reconcile.py`

---

## Q1: Explain `name_similarity` (lines 178–180)

```python
def name_similarity(odoo_name: str, stripe_name: str) -> int:
    """Token-set ratio handles word-order differences and extra words."""
    return fuzz.token_set_ratio(str(odoo_name).lower(), str(stripe_name).lower())
```

- Returns a 0–100 similarity score between two customer names.
- Lowercases both inputs before comparing.
- Uses `fuzz.token_set_ratio` from `rapidfuzz` — more forgiving than plain string comparison.
- Used in fuzzy matching step (lines 286–291); score must be >= `NAME_FUZZY_THRESHOLD` (70).

---

## Q2: Explain plain ratio ~60 / ~85 vs token_set_ratio of 100

**Plain ratio** = edit-distance based: `2 * matching_chars / total_chars_in_both_strings`

- `"acme corp pte ltd"` vs `"acme corp"` → ~60 (large surplus " pte ltd" penalises score)
- `"abc trading"` vs `"abc trading co"` → ~85 (small surplus " co", less penalty)

**token_set_ratio** works in 3 steps:
1. Find intersection (shared tokens): `{acme, corp}`
2. Form three strings: `t0` = intersection, `t1` = intersection + leftover_1, `t2` = intersection + leftover_2
3. Take the **best** plain ratio among `(t0,t1)`, `(t0,t2)`, `(t1,t2)`

Result: `ratio("acme corp", "acme corp") = 100` — extra words like "Pte Ltd", "Co", "Inc" don't penalise the score.

---

## Q3: Explain `llm_match_batch` (lines 189–255)

The Step 3 LLM fallback — called when exact reference and fuzzy name matching both fail.

**Signature:**
```python
def llm_match_batch(unmatched_odoo: pd.DataFrame, unmatched_stripe: pd.DataFrame) -> list[dict]
```

**Returns:** list of dicts, e.g.:
```json
{"odoo_invoice": "INV/2024/0012", "stripe_id": "ch_abc123", "confidence": "high", "reason": "..."}
```

**Steps:**
1. **Early exit** (line 201) — returns `[]` if either side is empty.
2. **Slim down data** (lines 204–210) — only 5 columns each sent to LLM to reduce token cost.
3. **Build prompt** (lines 212–245) — plain f-string with matching rules, confidence scale, JSON-only output instruction.
4. **Call LLM via LCEL chain** (lines 247–249): `prompt | chat | StrOutputParser()`
5. **Strip markdown fences** (lines 252–253) — defensive regex in case model wraps output in ` ```json ``` `.
6. **Parse & return** (line 255) — `json.loads(raw)`; hallucinated IDs are filtered at lines 341–342 in `reconcile()`.

**Why batch:** LLM sees all rows at once, enabling global reasoning and preventing one Stripe charge being claimed by two invoices.

---

## Q4: Explain lines 231–235 — data injection into LLM prompt

```python
Odoo invoices (unmatched):
{json.dumps(odoo_records, indent=2)}

Stripe charges (unmatched):
{json.dumps(stripe_records, indent=2)}
```

- These are inside the `f"""..."""` that builds `prompt_text`.
- `json.dumps(..., indent=2)` serialises the list-of-dicts into pretty-printed JSON at runtime.
- JSON chosen over CSV/table: self-describing (field name + value together), widely understood by LLMs, easy to produce from pandas `.to_dict()`.
- Only 5 columns each to avoid prompt bloat and token cost.

---

## Q5: Are session conversations saved to memory/history?

- **Conversation messages are NOT saved** — they exist only for the current session.
- **Persistent memory** lives in `C:\Users\User\.claude\projects\d--00-CODES-payment-reconciliation\memory\` as markdown files loaded at session start.
- Current memory files: `project_context.md`, `feedback_coding_style.md`.
- Explicit saves can be requested anytime; Claude writes them to the memory folder.
