# Text specification: app strings, charger display, push messages, error-code table, checklist, call-centre script, quick card and video subtitles

**From:** App and documentation teams, Huzhou Cenli Electric Technology Co., Ltd.
**Edition:** 2 November 2026
**Applies to:** the English text of `ui/ui-strings`, `ui/app-push`, `ui/error-codes`, `manual/commissioning-checklist`, `support/call-centre-script`, `manual/quick-card` and `manual/training-video`.

> **Header note.** Owners, site operators' staff and licensed electricians use the same app, and an owner who reads an instruction meant for an electrician may try to carry it out. In every app string and every push message addressed to owners or site operators (push `audience` `user` or `site`; every string whose key does not start with `installer.`), any opening of the charger, any test or measurement and any work on its wiring, protective devices or current transformer names the licensed electrician as the one who does it, even where the Chinese leaves who does it to context. Switching off the upstream circuit breaker or pressing the emergency stop button is not such work.

## 1. Counting rule

- Every Unicode character counts 1: letters, digits, spaces (including no-break and narrow spaces), punctuation, symbols (°, ², ·, Ω, ≤, ≥, –) and quotation marks.
- A placeholder in braces counts as the width the app reserves for its value, whatever its spelling: `{charger_name}` 16, `{kw}` 4, `{amps}` 2, `{min}` 3, `{time}` 5, `{code}` 3.
- No field, cell, box or cue line named here may contain a line break, except that a subtitle cue has at most two lines (section 7).
- A unit at its limit fits; one character more does not. The app and the charger cut or reject text over its limit without warning.

## 2. App and charger display strings (`ui/ui-strings`)

- Each string carries its own limit in `max`, set by the screen or display that shows it. Translate `text`; keep `key` and `max`.
- Keys starting with `hmi.` are shown on the charger's display, which has one line of the stated width. Keys starting with `installer.` appear only in installer mode, which only licensed electricians can open.
- An `hmi.err.*` string is the error-code table's display text (column D) for that code, followed by a space and the code, exactly as in the table, so that the display, the app and the table agree.
- Keep every placeholder exactly as written.

## 3. Push messages (`ui/app-push`)

- The push console gives each message's limits in its `limits` field (`title`, `body`), because the template depends on the audience and the icon. Translate `title` and `body`; keep `id`, `audience`, `status`, `sent_at` or `scheduled_at` and `limits`.
- `audience` is `user` (owners), `site` (site operators and their staff) or `installer` (licensed electricians registered with us).

## 4. Error-code table (`ui/error-codes`)

| Column | Content | Limit |
|---|---|---|
| A, B | Code and mnemonic | kept as written |
| C | Level: 故障 `Fault`, 告警 `Warning` | one of the two labels |
| D | Display text, which the charger shows followed by a space and the code (the `hmi.err.*` strings) | 30 |
| E | Possible cause | the number in column G of the same row |
| F | Action | the number in column H of the same row |

## 5. Commissioning checklist (`manual/commissioning-checklist`)

The checklist is filled in on a tablet in the commissioning screen of the app. Column C (check) and column D (pass criterion) have the limits in columns G and H of the same row. Column E (performed by) takes the glossary's English for the role. Column F (record) stays empty. Columns A, G and H keep their values.

## 6. Installer quick card (`manual/quick-card`)

The card is printed on a laminated sheet fixed inside the front cover. Each box's English must fit the limit given beside it on the card (the "英文限长" column), which the layout sets by the box's size at the minimum type height.

## 7. Video subtitles (`manual/training-video`)

- Keep every cue's number, start and end; do not merge, split, add or drop cues.
- At most 2 lines per cue and 42 characters per line.
- Reading speed: at most 17 characters per second (all characters of the cue's lines, spaces included, divided by its duration, end minus start, in seconds).
- Where one spoken sentence runs over several cues, its words may move between those cues, provided every fact, figure, model, condition and actor stays within that sentence's cues.
- No speaker labels and no bracketed notes such as [music].

## 8. Call-centre script (`support/call-centre-script`)

The script is shown in the support desk's call screen. Column D (say to the caller) fills the agent's prompt panel, which shows at most 160 characters; column E (escalation note) is copied into the second-line work-order field, which takes at most 90 characters. Both count under section 1. Column C (the call) has no limit but stays on one line. Columns A (number) and B (code) keep their values.
