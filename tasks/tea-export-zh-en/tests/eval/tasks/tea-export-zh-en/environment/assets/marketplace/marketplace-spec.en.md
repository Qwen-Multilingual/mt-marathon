# Larkspur Market: seller product feed specification (food and drink)

Version 4.1, July 2026. Sent to Qingya Tea UK Ltd (seller ID LKM-S-20417) by Larkspur Market seller support.

Larkspur imports your listings from one JSON file. Files that break these rules are rejected whole at upload, and
listings found to break the content rules after upload are suspended until fixed.

## File

A JSON object with exactly these keys:

- `seller_id`: your seller ID, as above.
- `feed_version`: `"4.1"`.
- `items`: an array with one object per product you sell, in any order.

## Item fields

Every item has exactly the following keys. Character limits count Unicode characters, including spaces and
punctuation.

| Key | Type | Rules |
|---|---|---|
| `sku` | string | Your own SKU, exactly as in your systems. |
| `gtin` | string | The 13-digit barcode number, as a string of digits. |
| `title` | string | At most 110 characters. See "Titles". |
| `bullets` | array of strings | Exactly 5 bullet points, each at most 120 characters. |
| `description` | string | At most 500 characters. Plain text, no line breaks. |
| `grade` | string or null | Your grade name, or null if the product has none. |
| `origin` | string | At most 60 characters: where the product was grown, as place, region, country. |
| `net_weight_g` | integer | Total net weight in grams. |
| `price_gbp` | number | Retail price in pounds, including VAT. |
| `organic` | boolean | `true` only if the product is certified organic for sale in the UK. |
| `protected_name` | string or null | The protected geographical indication the product is sold under, or null if none. |
| `brewing` | string | At most 140 characters: one complete everyday method a UK customer can follow (amount of tea, amount of water, water temperature, steeping time). |
| `search_terms` | array of strings | Up to 5 terms, each at most 30 characters, that shoppers might type. |

## Titles

Write titles as: brand, product name, product type, then the net weight. The product type must say what the product
is in plain English and must contain the word "oolong" for any oolong tea. End the title with the net weight, for
example "..., 75 g" or, for a multipack, "..., 6 x 20 g". Nothing else goes in a title: no tasting descriptors, grades,
claims, prices or promotional words.

## Content rules (all text fields, including search terms)

- No health, medicinal or nutrition claims, and no wording that implies them.
- No superlatives or claims you cannot substantiate ("best", "No. 1", "finest").
- No prices, discounts, offers, delivery promises or references to events in any text field; the price goes in
  `price_gbp` only.
- No URLs, email addresses, phone numbers, social media handles, or names of other shops, marketplaces or brands.
- No HTML, emoji or words in capitals for emphasis.
- English only.

Your listings must also meet UK law on food information, organic labelling and protected names; your own compliance
advice applies to every field.
