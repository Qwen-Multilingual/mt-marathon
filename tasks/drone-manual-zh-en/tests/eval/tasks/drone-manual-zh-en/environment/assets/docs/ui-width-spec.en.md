# English UI text limits: Wisp 2

**From:** App and firmware design, Shenzhen Kittiwake Intelligent Technology Co., Ltd.
**Applies to:** `app-strings.en.json`, `warning-prompts.en.json` and `quick-start.en.pptx`.

> **Header notes.** Limits are in characters, counted as in section 1. Write an ellipsis as the single character … (U+2026), never as three full stops: the app's text engine breaks lines after a run of full stops, and the single character counts 1. A unit at its limit fits; one character over does not. The app truncates text over its limit without warning, and the remote controller's firmware rejects a prompt whose title or message is over its limit, so the prompt is not shown at all.

## 1. Counting rule

- Every character counts 1: Latin letters, digits, spaces (including no-break and thin spaces), punctuation and symbols such as % and °.
- Zero-width characters (U+200B, U+FEFF) count 0.
- A placeholder in braces (`{h}`, `{reg}`) counts 5, whatever its name, because the app reserves five characters for its value.
- Limited fields never contain line breaks.

*Example:* `Lens ready in {n} s.` counts 22: 17 characters of text, spaces and punctuation, and 5 for the placeholder.

## 2. App strings

A string's limit is its `maxChars` where one is given. Otherwise it is its component's limit. The component is the second segment of the key: `<area>.<component>.<name>`.

| Component | Limit |
|---|---|
| `button` | 16 |
| `tab` | 14 |
| `badge` | 10 |
| `status` | 24 |
| `label` | 28 |
| `option` | 24 |
| `toggle` | 28 |
| `menu` | 28 |
| `title` | 30 |
| `empty` | 24 |
| `hint` | 48 |
| `toast` | 72 |
| `error` | 80 |
| `banner` | 90 |
| `dialog` | 160 |
| `body`, `help` | no limit (the text wraps) |

Keep every placeholder exactly as written, and keep the text valid: one placeholder name per pair of braces, no braces otherwise.

## 3. Warning prompts

Each prompt gives its own limits in its `limits` field (`title`, `message`, `action`), because the layout of a prompt depends on its icon and buttons. The limits apply to the English.

## 4. Quick-start card

| Shape | Limit |
|---|---|
| `Title` | 32 |
| `Callout` | 64 |
| `Body` and presenter notes | no limit |
