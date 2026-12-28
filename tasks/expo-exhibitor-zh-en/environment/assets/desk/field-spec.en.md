# LESE 2027 English text fields: specification

**From:** Digital Services Team, Lanjiang Tangyu International Exhibitions Co. Ltd.
**Edition:** 2, 20 October 2026
**Applies to:** the English deadline table on the exhibitor portal, the English app and portal notices, the English reminder emails and the English quick-guide card printed for the registration desks.

Every field below is filled from your files without editing. The portal, the app, the mailing tool and the card template cut or reject anything over a limit, so measure every limited unit before you deliver.

## 1. Counting

1. Every Unicode character counts 1: letters, digits, spaces (no-break and narrow spaces included), punctuation, quotation marks, apostrophes, dashes, slashes, brackets and symbols such as ≤, ≥ and ×.
2. No line breaks in any limited cell, field or box. No emoji.
3. A unit exactly at its limit fits; one character more does not.

## 2. Deadline table (`notices/deadline-table`)

The portal shows the table as cards on a phone, one row per card. The template's width for each row depends on the icons and buttons that row carries, so limits differ by row.

| Column | Content | Limit |
|---|---|---|
| B | What is due | the number in column F of the same row |
| C | Deadline | 44 |
| D | Who does it, how, and what happens if it is late | the number in column G of the same row |
| E | Submit to / book with | 36 |

Column A (row ID) and columns F and G keep their values. In column E, give each party by the term the glossary gives for it, never by its company name: the card shows column E as a button label.

## 3. App and portal notices (`notices/app-notices`)

Each item's `channel` decides where it appears: `push` (app push: lock-screen title and body), `banner` (one-line banner at the top of the portal; `text` only) or `portal` (portal notice: title and body). The content system writes each item's limits into the item as `title_max`, `body_max` or `text_max`, because the push, banner and notice templates differ by item type. Title and body are counted separately. Keep `id`, `channel`, `audience`, `status`, `sent_at`, `scheduled_at` and every `*_max` field as they are.

## 4. Reminder emails (`notices/reminder-emails`)

The mailing tool writes each email's `subject_max` and `preview_max` into its metadata line; the subject and the preview line (the grey text an inbox shows after the subject) are cut beyond them. The email body has no limit. Keep the metadata line unchanged. In the English file the two labelled lines read `**Subject:** …` and `**Preview:** …`; the mailing tool reads the text after the label.

## 5. Quick-guide card (`notices/quick-guide`)

An A4 card sent to every exhibitor with the welcome pack, and printed for the registration desks to hand to exhibitors' staff when they collect badges. Each box (column C) has the limit given in column D of the same row; column B (the box heading) has a limit of 28. Each box is read on its own, so it has to stand alone. Abbreviated month names (Mar, Feb) and units (t, m, kg) may be used.
