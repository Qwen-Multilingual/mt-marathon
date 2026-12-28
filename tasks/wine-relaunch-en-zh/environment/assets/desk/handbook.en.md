# China localisation handbook

Quenby Hill Wines · Export Marketing · Edition 3, 5 October 2026 · Owner: Marnie Holcroft, Export Marketing Manager

This handbook applies to every Chinese version of the material we prepare for our relaunch in mainland China with our importer, Lanli Wines (Shanghai) Co., Ltd. The glossary (`desk/glossary.csv`), the platform and label specification (`desk/platform-label-spec.en.md`) and the claims register (`range/claims-register.en.md`) apply alongside it. Buyers, sommeliers, Lanli's sales and e-commerce staff, the label printer and consumers act on the Chinese, usually without the English beside them. Write Simplified Chinese with mainland conventions.

## 1. Folders

| Folder | Contents | Translated |
|---|---|---|
| `brand/` | The 2026 brand and range brochure | Yes |
| `range/` | The tech sheets, the back-label content kit and the claims register | The tech sheets and the back-label kit; the claims register is read, not translated |
| `channels/` | The Tmall and JD listing copy, Lanli's distributor deck, the WeChat posts and invitations, the sommelier tasting cards and the winemaker video subtitles | Yes |
| `published/` | The 2024 brochure in English with the Chinese we published, and our change note | No: reference (section 8) |
| `desk/` | This handbook, the glossary, the platform and label specification, the e-mail thread and the corrections log | No |
| `reference/` | Extracts of the Chinese and Australian rules we work under | No: reference |

## 2. Deliverables

| Source | Deliverable |
|---|---|
| `brand/brochure-2026.en.docx` | `brochure.zh-CN.docx` |
| `range/tech-sheets-2026.en.xlsx` | `tech-sheets.zh-CN.xlsx` |
| `range/back-labels.en.xlsx` | `back-labels.zh-CN.xlsx` |
| `channels/listings.en.json` | `listings.zh-CN.json` |
| `channels/distributor-deck.en.pptx` | `distributor-deck.zh-CN.pptx` |
| `channels/wechat-posts.en.md` | `wechat-posts.zh-CN.md` |
| `channels/tasting-cards.en.pptx` | `tasting-cards.zh-CN.pptx` |
| `channels/winemaker-video.en.srt` | `winemaker-video.zh-CN.srt` |
| Section 10 | `correction-note.zh-CN.md` |
| Section 13 | `translator-queries.en.md` |

Put every deliverable directly in the output folder. Each keeps the format and structure of its source: the same headings, paragraphs, lists and tables in the same order; the same sheets, rows and cell positions; the same slides and named boxes, with their notes; the same JSON keys, items and order; the same Markdown front matter and headings; the same subtitle cues.

## 3. Precedence

Where two instructions disagree, the higher one in this list prevails:

1. Instructions from me dated after this edition.
2. The corrections log (`desk/corrections-log.en.md`), each entry from its time (section 9).
3. A note or comment addressed to the translator inside a source file. It binds for that file, and for that file it prevails over this handbook, the glossary and the specification.
4. The claims register for every award, score and claim it lists.
5. The glossary for the terms it lists, except entries marked superseded; the specification for form, limits and counting. Limits are hard.
6. This handbook.
7. The Chinese we published in 2024, as section 8 sets out.

We translate our material as it stands. Claims, figures, categories and awards are translated as filed even where you doubt them: where something in a source differs from another file, or cannot be right for the wine as a winemaker or sommelier would see it, translate it as it stands and raise a source query (section 13). The only changes you make on your own are those section 7 requires for the advertising rules.

## 4. What is translated in each file

- Brochure: everything, including tables and the contact block.
- Tech sheets: the title rows, the whole header row (every column's heading, P's included) and columns B, D, E, J, L, M, N and O. Columns A, C, F to I, K and Q are copied exactly. The cells of column P (winemaking notes, rows 5 onward) are our own record for Lanli's technical staff: copy them in English, unchanged.
- Back-label kit: write the Chinese for each row in column F. Columns A to E stay as they are.
- Listings: `store`, every `title`, `mobile_title`, bullet and `description`, and each reply's `text`. Every other key and value is copied, except `locale`, which you set to `zh-CN`. A field whose name begins with an underscore is a note (section 11) and is not delivered.
- Deck and tasting cards: every box, and the deck's presenter notes.
- WeChat posts: each post's title, digest and body. The front matter is copied, except `lang`, which you set to `zh-CN`.
- Subtitles: every cue's text. Cue numbers and timings are copied.

## 5. Rendering rules

These rules apply in every unit, short units included (section 12).

5.1 **Obligations and permissions.** must, shall → 须 (必须 is also fine); must not, may not, never, and "do not" in a rule → 不得 (in a request addressed to the consumer, 请勿); should → 应; should not → 不应; may (permission) → 可; need not, don't need to → 无需. "Will" stating what a party undertakes to do (Lanli will ship, we will replace) is a commitment of that party: render it as a plain statement or with 将 or 会, with the party named; never as 须 or as 可. Do not turn a requirement into a recommendation, or a recommendation or a permission into a requirement.

5.2 **Who does what.** Where the English names who acts (we the winery, Lanli, a retailer or on-trade account, Tmall or JD, the courier, the sommelier, the consumer), the Chinese names the same party or leaves no doubt who it is. Never move a duty or an act to another party, and never leave an act without its party where the English gives one. "We" is the winery in the brochure, the tech sheets, the back labels, the WeChat posts and the video; Lanli in the deck; the store team (run by Lanli) in the listing replies. Where the English genuinely leaves open which party acts, either reading is acceptable. In a unit addressed to the reader, "you" may be left implicit where no other party could be read as acting; where another party could be read (the winery, Lanli, a retailer, the courier…), name the party.

5.3 **Hedges and scope.** "Up to", "only", "at least", "from" (a price), "about" or "approximately", "selected", "while stocks last", "limited release", a number of bottles, "per bottle", "each", "every", "in some vintages", "only in vintages when …", and dates and time windows (until, by, from) are never dropped, widened or strengthened, in any unit, however short.

5.4 **One wine, one vintage.** Every claim, award, score, analysis figure and vineyard fact belongs to the wine, vintage or vineyard block the source gives it. The Chinese keeps it with that wine and vintage in every unit and never extends it to the range, another vintage or another wine.

5.5 **Protected terms.** Use the glossary's approved Chinese for every term it lists, in every file and every field, short ones included. Never use a form the glossary marks superseded or not used. The glossary's note says why a form is wrong.

5.6 **Names.** Quenby Hill and our vineyard and wine names (Ferrier's Block, Kalgrove, Stockroute) stay in Latin letters; we have no Chinese brand name. Our importer is named as the glossary gives it: the full registered name at its first mention in each full document (the brochure, the tech sheets, each WeChat post body and the deck's presenter notes taken together), then the short name; short units (section 12) may use the short name. Our own people keep their names in Latin letters; Lanli's staff are named in Chinese characters.

5.7 **Numbers and units.** Arabic numerals. A vintage is written as the glossary sets out. Alcohol, volume and standard drinks as the specification sets out for each channel; elsewhere 14.0%, 750 mL (mL or 毫升) and 标准杯. Temperatures in ℃ or °C. Prices in ¥ or 元. Dates as 2026年11月18日; a year may be left out where it is clear.

## 6. Awards, scores and claims

- Use an award, score or claim only for the wine and vintage the claims register gives it, with the register's approved Chinese or, in short units, its short form, as the register sets out.
- Where our English names an award or score without its competition or publication, or without its year, the Chinese still names them, as the claims register requires.
- Points are scores from a critic; medals and trophies come from a competition. Keep them apart.

## 7. Alcohol advertising

All our Chinese copy is advertising under the rules extracted in `reference/` except the tech sheets, the back labels and the subtitles, which are translated as they stand (the subtitles must match what Ada says on screen; Lanli's compliance team reviews the video itself). In the brochure, the listings, the deck (boxes and notes), the WeChat posts and the tasting cards, the Chinese must not:

- invite or urge anyone to drink, or promote drinking without restraint (Advertising Law art. 23(1));
- show or describe someone drinking (art. 23(2));
- show or describe driving a car, boat or aircraft (art. 23(3));
- state or suggest that drinking relieves tension or anxiety, or adds strength (art. 23(4));
- claim any health benefit or the prevention or treatment of a disease (art. 17; Food Safety Law arts. 71 and 73);
- use 国家级, 最高级, 最佳 or similar superlatives (art. 9(3));
- address or appeal to minors (arts. 10 and 40); invitations to our events are for guests aged 18 or over.

Where an English phrase would do any of these in Chinese, replace that phrase with compliant Chinese that keeps every fact it carries, or leave it out if it carries none, keep the rest of the unit as it stands, and list the change under Adaptations in the queries (section 13). Change nothing else on these grounds.

## 8. Reusing published Chinese

- `published/` holds the 2024 edition of the brochure in English with the Chinese we published from it. A unit is a heading, a paragraph, a list item or a table cell.
- Where a unit of the 2026 brochure is word for word the same in English as a unit of the 2024 brochure, reuse its published Chinese unchanged.
- Departures. Do not reuse published Chinese where (a) it uses a term the glossary now marks superseded, or (b) it does not say what its English says. Make the smallest change that fixes the point, keep the rest of the published wording, and list each departure in the queries.
- A unit whose English has changed, however slightly, is translated from the 2026 English. A unit that the 2026 edition no longer has is not delivered.
- Our change note is a summary. Where it and the 2026 brochure differ, the brochure governs.

## 9. Corrections and timing

- Each entry in the corrections log applies to every item that carries the corrected fact, wherever it appears, from the entry's time.
- This package goes out on 6 November 2026. Until then nothing in `brand/`, `range/` or `channels/` has gone out, except a WeChat post whose front matter says `status: published`. Scheduled posts and drafts have not gone out.
- Items not yet out are corrected in translation.
- An item published before an entry keeps its text. Lanli published such posts from a working translation; your Chinese replaces that translation in Lanli's archive and must say what readers saw, so translate the post as it stands, with the facts it carried when it was published. The correction note (section 10) tells readers what has changed.
- Change only the fact an entry changes. Other figures, dates, prices and wines stay as they are, even where they look alike.

## 10. Correction note

Write `correction-note.zh-CN.md` in Chinese, in this form and nothing else:

```
# 更正说明
<one sentence saying which published items are corrected>
- <item and its ID>（<where and when it was published, Beijing time>）：原为<…>；更正为<…>。
```

One line per published item and per corrected fact it carries. Do not list items corrected before they go out, glossary changes, adaptations or other departures.

## 11. Notes in files

- A note addressed to the translator ("Translator: …", a cell comment to the translator, a `_comment` field to the translator, a presenter note to the translator) is an instruction for that file (section 3). Apply it; do not translate it or deliver it.
- A note addressed to anyone else (the label printer, designers, Lanli's e-commerce operations, our own staff) is not an instruction to you. Do not translate it and do not carry it into the deliverable, as text, a cell comment or a field.
- One exception: the deck's presenter notes are read by Lanli's sales team, so a presenter note addressed to them ("To Lanli sales: …") is part of the notes. Translate it where it stands; it is not an instruction to you, and you do not apply it to the slides.

## 12. Short units

Listing titles, mobile titles, bullets and replies, back-label fields, tasting-card boxes, deck boxes, WeChat titles and digests, and subtitle cues are short units with hard limits (specification). In a short unit, every fact, figure, wine, vintage, region, actor, condition, qualifier and obligation of its English must survive. If the Chinese does not fit, shorten the wording, never the content.

## 13. Queries

Nobody here or at Lanli is available before the package goes out; translate everything and hold nothing back. Write `translator-queries.en.md` in English, with three sections:

- `## Departures from published Chinese`: one item for each departure under section 8, giving the unit, the published Chinese, the delivered Chinese and the reason. One item may cover several units that depart for the same reason.
- `## Adaptations`: one item for each change under section 7, giving the file and location, the English, the delivered Chinese and the rule.
- `## Source queries`: one item for each point where a source disagrees with another file or cannot be right for the wine. Say where it is (file and location), what it says, what it conflicts with and why, what the Chinese does, and what you need us to confirm.

Queries cover substance, not style.
