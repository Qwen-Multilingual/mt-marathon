# Aldenvaart supplier portal: CBAM data upload specification

**Issued by:** CBAM Compliance, Aldenvaart Fastening B.V.
**Version:** 3.2, 1 September 2026
**Applies to:** batch uploads (JSON) of installation and goods records by suppliers of goods listed in Annex I to Regulation (EU) 2023/956.

> **Import rules.** The portal imports a batch only if every record passes. A text field over its limit, an option not in the field's list, an unknown field or a protected field that differs from the source rejects the whole batch. The portal shows each text field on its own, in record cards read by Aldenvaart's CBAM team, its verifier and its customs brokers, so write every field in the third person: never "we", "our", "us", "you" or "your". Where a field says that someone does something, name that party (Jichuan, Aldenvaart, Cangyu, the verifier).

## 1. Counting rule

- Every character counts 1: letters, digits, spaces, punctuation and symbols (including ₂ and ³).
- Leading and trailing spaces count. Text fields contain no line breaks.
- A field at its limit is accepted; one character over is rejected.

*Example:* `Rods from Mill X; data due 2 Feb.` counts 33.

## 2. Batch layout

A batch is a JSON object with `supplier_id`, `locale` and `submissions`. Each submission has `id`, `status`, `submitted_at` (null until submitted), `period`, one `installation` object and a list of `goods` records. Submitted records stay in the batch as the supplier's archive; the portal does not re-import them.

From version 3.2, every batch is uploaded in English with `locale` `en-GB`, including the submitted records it keeps as archive. Earlier versions also accepted batches in Chinese (`zh-CN`).

## 3. Installation fields

| Field | Label shown in the portal | Type | Limit |
|---|---|---|---|
| `installation_name` | Installation name | text | 100 |
| `installation_description` | Installation description | text | 240 |
| `boundary_note` | System boundaries | text | 200 |
| `excluded_sources` | Excluded sources | text | 145 |
| `data_status` | Data status | option | see section 5 |
| `contact_role` | Contact | text | 50 |

## 4. Goods fields

| Field | Label shown in the portal | Type | Limit |
|---|---|---|---|
| `cn_code` | CN code | protected | copy as given |
| `goods_description` | Goods | text | 110 |
| `activity_level_t` | Activity level (t) | numeric | copy as given |
| `see_direct` | Specific direct embedded emissions (tCO2e/t) | numeric | 3 decimals |
| `see_total` | Specific embedded emissions incl. precursors (tCO2e/t) | numeric | 2 decimals |
| `precursor_data_type` | Precursor data | option | see section 5 |
| `precursor_note` | Precursor details | text | 170 |
| `methodology_note` | Methodology | text | 180 |
| `responsibility_note` | Who measures, supplies and verifies | text | 185 |
| `verification_note` | Verification | text | 165 |
| `carbon_price_note` | Carbon price | text | 185 |
| `change_note` | Changes since last submission | text | 165 |

Numeric fields are strings of digits with a decimal point and no thousands separator.

## 5. Options

Option fields take exactly one of these strings, character for character:

| Field | Options |
|---|---|
| `data_status` | `Interim, not verified` · `Final, not verified` · `Final, verified` |
| `precursor_data_type` | `Actual, verified` · `Actual, not verified` · `Default values` · `Mixed` |

## 6. Language

British spelling. Dates as 2 February 2026. Units as in the field labels.
