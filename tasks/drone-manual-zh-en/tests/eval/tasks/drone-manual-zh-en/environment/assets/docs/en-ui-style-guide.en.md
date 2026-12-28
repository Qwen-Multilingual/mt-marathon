# English UI and documentation style guide: Wisp 2

**Owner:** Technical Documentation, Shenzhen Kittiwake Intelligent Technology Co., Ltd.
**Applies to:** the English app strings, warning prompts, user manual, release notes, quick-start card, spec sheet and tutorial subtitles.

## 1. Variety and voice

- US English, US spelling.
- Address the reader as *you*. Call the product *the aircraft* (or *the Wisp 2*), never *the drone*, and the hand unit *the remote controller*.
- Plain, direct sentences. One instruction per sentence where possible.

## 2. Who acts

Chinese copy often leaves out who acts. English must say it, or make it unmistakable from the same unit:

- **the aircraft** for anything the aircraft does by itself (returns, hovers, lands, stops climbing);
- **the app** for anything the app does (shows, blocks, asks);
- **you** (the pilot) for anything the reader must or may do;
- **the owner** for anything only the aircraft's owner can do;
- **ATC** for approvals.

An automatic action stays automatic and an instruction stays an instruction: never turn "the aircraft lands automatically" into "land now", or the reverse. In short strings, a colon, a subject or an imperative may carry the actor, but the reader must still be able to tell who acts.

## 3. Obligation and possibility

| Chinese | English |
|---|---|
| 须, 必须, 应当 | must |
| 不得, 禁止 | must not, do not |
| 不能, 无法 (unable) | cannot, can't |
| 可以, 可 | can (able), may (allowed) |
| 建议 | we recommend |
| 请 + verb | imperative (no "please" in strings) |
| 仅, 只, 只有 | only |

Keep conditions with what they govern: a condition (*if*, *when*, *unless*, *only when*) is never dropped to save space.

## 4. Capitalization and punctuation

- Title Case for buttons, tabs, menu items, toggles, setting labels, options, screen and dialog titles, prompt titles and prompt actions. Sentence case for everything else.
- Toasts, hints that are full sentences, banners, dialog bodies, help texts and prompt messages end with a period. Buttons, labels, titles and options take no closing period.
- Straight or typographic quotation marks and apostrophes are both acceptable; be consistent within a file.

## 5. UI labels in running text

- When the manual, the release notes, the quick-start card or the subtitles name an app label (a button, tab, menu item, setting, option or prompt title), use the delivered English of that label exactly.
- In Markdown, put the label in bold: **Gimbal Mode**. A path through menus is written with `>`: **Settings > Gimbal**. In the card and the subtitles, write the label without bold.
- Flight modes are named as on the mode selector, followed by *mode* in running text: *Cine mode*.

## 6. Numbers, units and dates

- Numerals for all measurements and counts in strings, prompts, the card, the spec sheet and the subtitles.
- A space between a number and its unit: 37 m, 2.6 m/s, 41 min, 3 °C. No space before %: 64%.
- Ranges with an en dash and no spaces (17–23 m) or with *to*.
- Thousands separators in numbers of five digits or more in running text (12,500).
- Dates: March 4, 2027. Times on the 24-hour clock: 13:40.
- Money: RMB 340.

## 7. Regulations

- First mention in a document: *the Interim Regulations on the Flight Management of Unmanned Aircraft*; afterwards *the Regulations*. Cite articles as *Article 9*.
- Translate a quotation from a regulation faithfully, inside quotation marks, and keep the regulation's own distinctions: its classes of aircraft, its kinds of airspace, *owner* versus *pilot*, and its obligations (*shall* or *must*) and permissions (*may*).
- Use the glossary's terms for regulatory concepts.
