# IP portal, deadline alerts, docket tracker, claim chart and board deck: English specification

**Issued by:** Group Patents, Velquist Kaffeesysteme AG
**Version:** 3.1, October 12, 2026
**Applies to:** English matter records imported into the Group IP portal (JSON), deadline alerts the portal pushes to counsel (JSON), docket trackers shown on the Group IP dashboard (Excel), claim charts loaded into outside counsel's chart viewer (Excel) and IP Board briefing decks (PowerPoint) prepared by Group companies.

> **Header notes.** Each unit is shown on its own: a portal field in a mobile alert, an alert as a push notification or a text message, a tracker cell as a dashboard tile, a chart cell in a fixed tile of the chart viewer, a deck box on a shared screen. A reader must understand each unit without the rest of the record. Where a unit says that someone did, must, may or will do something, name that party (Velquist Ningbo, the petitioner, the panel, CNIPA, the court, outside counsel, Group Licensing, the IP Board). Where a unit gives a period, state the event it runs from. Limits are hard: the portal rejects the whole record if one field is over its limit; the dashboard and the chart viewer cut a cell at its limit without warning; the deck template does not shrink text; the text-message gateway does not split a message. Names: in these units CNIPA and the Beijing Intellectual Property Court may be written `CNIPA` and `Beijing IP Court` from the first mention; the full names at first mention apply only to the decision, the hearing record and the amended claims.

## 1. Counting rule

- Every character counts 1: letters, digits, spaces, punctuation and symbols.
- Leading and trailing spaces count. Limited texts contain no line breaks.
- A text at its limit is accepted; one character over is not.

*Example:* `Agent files reply by June 3.` counts 28.

## 2. Portal record (JSON)

The record keeps `matter_id`, `locale`, `matter` and `notifications`, in that order. Set `locale` to `en-US`. The portal rejects unknown fields. Notifications keep their `id`, `status` and `sent_at`; the portal stores sent notifications as the archive of what was sent and never re-sends them.

| Field | Limit |
|---|---|
| `matter.title` | 99 |
| `matter.case_ref` | 71 |
| `matter.patent` | 103 |
| `matter.parties` | 128 |
| `matter.decision` | 153 |
| `matter.service` | 139 |
| `matter.amendment` | 264 |
| `matter.evidence_basis` | 267 |
| `matter.reasoning` | 246 |
| `matter.appeal_window` | 237 |
| `matter.licensing` | 197 |
| `matter.risk_note` | 212 |
| `matter.next_steps` | 302 |
| `matter.owner` | 27 |
| `notifications[].audience` | 40 |
| `notifications[].subject` | 90 |
| `notifications[].body` | 450 |

## 3. Docket tracker (Excel)

- Keep the sheet layout: title and subtitle rows, the header row, one row per action, columns A to I.
- Column A (ID) and column I (limits) are copied as they stand.
- Columns B (action), D (period and start), F (if missed) and H (notes): the limit for each row is in its column I, written as letter and number (`B 175` means column B of that row may hold 175 characters). A cell holding only a dash has no limit.
- Column C (who acts): 50.
- Column E (due date): a date written as `Jun 3, 2025 (Tue)`, or `TBC` where the date is not yet known.
- Column G (status): exactly one of `Open`, `In progress`, `Done`, `Awaiting IP Board`, `Awaiting other side or court`.

## 4. Claim chart (Excel)

- Keep the sheet layout: the title row, the header row, one row per feature or claim, columns A to F.
- Column F (limits) is copied as it stands.
- Columns B (technical feature), C (Evidence 1), D (other evidence) and E (status): the limit for each row is in its column F, written as in the tracker. A cell holding only a dash has no limit.
- Column A (reference): 30.

## 5. Board deck (PowerPoint)

| Text | Limit |
|---|---|
| shape `Title` | 112 |
| shapes `Box 1` and `Box 2` | 240 |
| presenter notes | no limit |

Keep the slide order and the shape names.

## 6. Deadline alerts (JSON)

The alert feed keeps `feed_id`, `locale`, `channel` and `alerts`, in that order. Set `locale` to `en-US`. The portal rejects unknown fields. Each alert keeps its `id`, `send_at`, `status` and `to`; only `title` and `body` are text. Dates may be written short (`Jun 3`).

| Field | Limit |
|---|---|
| `alerts[].title` | 60 |
| `alerts[].body` | 160 |

The push notification shows the title above the body. The text message carries the body alone, in one segment of 160 characters, so the body must stand on its own.
