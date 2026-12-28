# Webinar Deck Template: English (WT-EN-3)

Qichuan Developer Relations · Revision 2 (May 2026)

Our English webinar decks are built on the 16:9 template WT-EN-3. They are streamed during the session and then posted, with their speaker notes, in the developer portal's webinar library, where integrators who could not attend rely on the notes. The streaming tool and the portal viewer render each text box at a fixed size, so the limits below are hard limits: text that does not fit is cut off.

## 1 Slides and shapes

1. Keep the number and order of the slides of the source deck.
2. Each slide uses the text boxes named in the source deck: `Title`, `Body` and, where the source slide has one, `Callout`. Keep these shape names; the template engine maps text to them.
3. `Body` holds one point per paragraph. Keep one English paragraph for each source paragraph, in the same order.

## 2 Character limits

| Text box | Maximum characters |
|---|---|
| `Title` | 50 |
| Each `Body` paragraph | 90 |
| `Callout` | 110 |

Limits count every character, including spaces and punctuation.

## 3 Content

1. Slide text condenses the source; it does not summarize it. Every fact, figure, condition, deadline and party named in a source paragraph must still be in its English paragraph. Drop words, not facts.
2. Field names, enum values, endpoints and error codes keep their exact spelling and casing. Slides are plain text: no backticks or other markup.
3. Speaker notes have no limit and are translated in full. A presenter cue, the bracketed word that opens a note in the Chinese deck (for example 【休息】), becomes an English cue in square brackets at the start of the note (for example [Break]).
4. Spelling, dates, times, numbers, terms and contact details follow the docs style sheet and terminology.csv.
