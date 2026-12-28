# Customer instructions on refused presentations: message and portal field specification

**Issued by:** International Trade Services, Jiangsu Lanting Bank Co., Ltd. Changzhou Branch
**Version:** 4.2, 1 June 2026
**Applies to:** a beneficiary's response to a refusal under an export credit presented through us (part A), and the discrepancy case it opens on our trade portal (part B).

> **Header notes.** We send your response to the issuing bank in our own name as an authenticated free-format message. In the message, WE, US and OUR therefore mean the presenting bank. Write THE BENEFICIARY for your company, YOU or THE ISSUING BANK for the issuing bank and THE APPLICANT for the applicant; never write WE for your company. The issuing bank's examiners read each field on its own, so every field names who is to act and gives any date in full. Limits are hard: our system rejects a message in which any line or field is too long or contains a character outside the set in section A2, and the portal rejects an over-length field.

## Part A. Response message (upload file `.txt`)

### A1. Layout and counting

- The file holds the fields of section A3 in that order. Each field starts on a new line with its tag (for example `:79B:`), followed directly by the first line of text; further lines of the same field follow on their own lines. The tag does not count.
- Every character of a line counts 1: letters, digits, spaces and punctuation. A line holds at most 35 characters; a line of 35 fits, one of 36 does not.
- A field holds at most the number of lines in section A3. Lines are not padded; there are no blank lines inside a field and no blank lines between fields.
- A line must not begin with a colon (`:`) or a hyphen (`-`).
- Words are not split between lines.

*Example (not from this job):*

```
:D2:THE CARGO WAS LOADED ON BOARD ON
03 MAR 2025, AS THE ON BOARD
NOTATION SHOWS.
```

### A2. Characters

Only these characters may be used: upper-case letters A to Z, digits 0 to 9, the space, and `/ - ? : ( ) . , ' +`. Lower-case letters and every other character are rejected, including `%`, `&`, `"`, `;`, `*`, `@`, `#`, `=`, `!`, `_`, typographic quotation marks and apostrophes, en and em dashes, and any non-Latin character. Write PCT or PERCENT for `%` and AND for `&`; quote with the apostrophe `'`.

### A3. Fields

| Tag | Content | Lines | Notes |
|---|---|---|---|
| `:20:` | Our reference for the presentation | 1 | Copy as given; 16 characters at most |
| `:21:` | The issuing bank's reference of the refusal | 1 | Copy as given; 16 characters at most |
| `:23:` | Credit number | 1 | Copy as given; 16 characters at most |
| `:32B:` | Currency and amount of the presentation | 1 | Copy as given: currency code, then the amount with a comma as decimal mark, no spaces |
| `:D1:` to `:D9:` | Response to the discrepancy with that number in the refusal | 14 | One field for each discrepancy raised, in number order |
| `:79A:` | Waiver | 8 | |
| `:79B:` | Documents | 7 | |
| `:79C:` | Charges | 5 | |
| `:79R:` | Reservation of rights | 4 | |
| `:72Z:` | Sender to receiver information | 8 | |

## Part B. Trade portal discrepancy case (`.json`)

### B1. Counting

The counting rule of section A1 applies (every character counts 1), except that lower-case letters and the full Latin character set are allowed and a field is one line: no line breaks. A text at its limit fits; one character over is rejected.

### B2. Fields

| Key | Limit |
|---|---|
| `title` | 120 |
| `summary` | 400 |
| `discrepancies[].position` | 170 |
| `discrepancies[].action` | 160 |
| `discrepancies[].action_by` | 56 |
| `discrepancies[].due` | 50 |
| `waiver` | 350 |
| `documents` | 350 |
| `risk` | 320 |
| `contacts` | 220 |
| `next_steps[]` | 150 each |

- Keys, order, `case_type`, `credit_number`, `our_ref`, `issuing_bank_bic`, `no`, `raised_on` and `raised_in` are imported as they are; the portal rejects a case in which any of them differs from the draft.
- `as_stated` holds the issuing bank's own wording and is imported as it is.
- `_comment` fields are never imported.
