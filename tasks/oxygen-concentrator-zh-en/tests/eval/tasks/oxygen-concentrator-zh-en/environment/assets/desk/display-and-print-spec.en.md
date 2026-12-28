# English display, app and print specification: CX-5C and CX-3P

**Issued by:** Product Design, Changzhou Chengxiu Medical Devices Co., Ltd.
**Version:** 2.0, 1 September 2026
**Applies to:** the English of the device display messages, the Chengxiu Breathe app, labels and carton panels, the quick-start card, the service engineer training deck and video subtitles for the CX-5C and CX-3P.

> **Header notes.** Every limit below is hard. The display firmware build rejects any line over its limit, the app cuts text at its `maxLen` without warning, and a label or card panel over its limit can only be printed below the minimum legible type size, which the UK Responsible Person will not accept. The CX-5C and CX-3P displays use a fixed-width font of 24 character cells per line that holds printable ASCII characters only (letters, digits, space and ! " % & ' ( ) + , - . / : ; ? =). The display cannot show °, ², ³, ₂, ±, typographic quotes, dashes or the ellipsis character: on the display write O2, not O₂, and use straight quotes and the hyphen-minus only.

## 1. Counting rule

- Every character counts 1: letters, digits, spaces, punctuation and symbols.
- A placeholder in braces (`{n}`, `{h}`, `{p}`, `{v}`) counts 2, whatever its name, because the app reserves two characters for its value.
- Limited fields and cells contain no line breaks.
- A unit at its limit fits; one character over does not.

*Example:* `Tank {n} ready.` counts 14: 12 characters of text, spaces and punctuation, and 2 for the placeholder.

## 2. Device display messages

| Cell | Limit |
|---|---|
| Line 1 (message title) | 24 |
| Line 2, Line 3, Line 4 (message body) | 24 each |

- The display shows the four lines of a message as given; it does not wrap text. A word is not split across two lines.
- Lines 3 and 4 may be left empty.
- The help text (column I) is shown in the app's alarm detail page and in service materials, not on the display: it has no limit and is not restricted to the display's character set.

## 3. App strings

Each string's limit is its `maxLen` in the source file. The app shows push notifications on the phone's lock screen, where the rest of the app is not visible.

## 4. Labels and carton panels

Each row's limit is in column E of the labels workbook. Symbols such as ±, ~ and ° may be used on labels and cartons.

## 5. Quick-start card

| Cell | Limit |
|---|---|
| Heading row | 50 |
| Step name (left column) | 16 |
| Step text (right column) | 150 |

## 6. Service engineer training deck

| Shape | Limit |
|---|---|
| `Title` | 60 |
| `Point 1`, `Point 2` | 165 each |
| Presenter notes | no limit |

Each box is projected on its own, so each must make sense on its own.

## 7. Subtitles

- At most 42 characters per line and 2 lines per cue.
- Reading speed at most 17 characters per second: the characters of a cue's lines divided by its duration (end time minus start time) in seconds.
- Keep every cue's number and its start and end times. A sentence spoken across several cues may be redistributed among those cues; every fact, figure, condition and actor of the sentence stays in the cues of that sentence.
- No speaker labels, brackets or notes.
