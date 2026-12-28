# China channel specification: AW26 launch

**From:** China e-commerce team, Hollinfell Trading (Shanghai) Co., Ltd. Version 2, 24 October 2026.
**Applies to:** the Chinese copy for the AW26 launch. The voice guide and the claims register apply in full inside every limit.

## 1. Files

| English file | Chinese deliverable |
|---|---|
| `campaign/aw26-copy-deck.en.docx` | `product-stories.zh-CN.docx` |
| `channels/tmall/listings.en.json` | `tmall-listings.zh-CN.json` |
| `channels/xiaohongshu/note-drafts.en.md` | `xiaohongshu-notes.zh-CN.md` |
| `channels/stores/store-and-tags.en.xlsx` | `store-and-tags.zh-CN.xlsx` |
| `livestream/rehearsal-transcript.en.md` and `livestream/host-notes.en.docx` | `livestream-script.zh-CN.docx` |
| `film/campaign-film.en.srt` | `campaign-film.zh-CN.srt` |

Queries go in `translator-queries.en.md` (voice guide 11).

## 2. How we count

Each limit is counted the way the system that shows the text counts it.

**Tmall.** Tmall's item publishing rules count a title in bytes: a Chinese character or a full-width punctuation mark counts 2; a Latin letter, a digit, an ASCII punctuation mark and a space count 1. A title is limited to 60 bytes (30 Chinese characters). Tmall allows a selling point of up to 150 characters; our house rule is stricter and counts the selling point in bytes in the same way, up to 150, so that it shows in full wherever the store displays it.

**Xiaohongshu.** We count every character as 1, whatever it is: a Chinese character, a letter, a digit, a punctuation mark, a space or an emoji. A note title is limited to 20; a note body to 1,000, with the tags at the end of the body counted in it.

**Print and screen** (hang tags, shelf talkers, posters, livestream straps and subtitles). A Latin letter, a digit, an ASCII punctuation mark or symbol (such as % and /) and a space count ½. Every other character counts 1: a Chinese character, a full-width punctuation mark, and symbols such as ·, ², ° and −. Line breaks are not counted. Where an English line carries an asterisk, keep the asterisk in the Chinese and in its footnote line.

*Example:* `M码重295 g` counts M (½) + 码 (1) + 重 (1) + `295` (1½) + space (½) + g (½) = 5.

## 3. Tmall listings

`tmall-listings.zh-CN.json` keeps the English file's keys and order. `listing_id`, `style` and `fit` are copied unchanged; `locale` becomes `zh-CN`; `season` stays. Translate `store`, each `title`, each `sell_point`, and every `heading` and `text` in `detail` and `service_template`.

| Field | Limit | Shown as |
|---|---|---|
| `title` | 60 bytes | the product title in search and on the product page |
| `sell_point` | 150 bytes | the selling-point line under the title |
| `detail`, `service_template` | none | the detail page |

A title starts with Hollinfell and the style name. A field over its limit is rejected by the back end.

## 4. Xiaohongshu notes

`xiaohongshu-notes.zh-CN.md` keeps one section per note with its heading, starting `## N1` to `## N6` (the rest of the heading may be translated), and the labels **Title:**, **Body:** and **Tags:** in English, each followed by the Chinese. The two lines at the top of the English file are for us; leave them out. Tags become Xiaohongshu topics (#话题), written for Chinese search.

| Field | Limit |
|---|---|
| Title | 20 characters |
| Body plus tags | 1,000 characters |

Line breaks are not counted.

## 5. Hang tags, shelf talkers and posters

`store-and-tags.zh-CN.xlsx` keeps the English workbook's sheets, rows and columns. The Chinese goes in the Chinese column of each row; the other columns stay as they are. Each field is fixed by its print template:

| Sheet | Field | Limit |
|---|---|---|
| Hang tags | F1, F2 (front panel) | 12 |
| Hang tags | B1 to B7 (back panel, one printed line each) | 18 |
| Shelf talkers | Headline | 10 |
| Shelf talkers | Body | 48 |
| Shelf talkers | Small print | 64 |
| Posters | Headline | 8 |
| Posters | Subline | 24 |
| Posters | Small print | 80 |

## 6. Livestream script

`livestream-script.zh-CN.docx` is the host's script, laid out as the host notes describe. Straps use the studio's lower-third template: one line, at most 14 per strap.

## 7. Campaign film subtitles

`campaign-film.zh-CN.srt` keeps every cue of the English file with its number, start and end. The file carries the voice-over and the film's on-screen legal supers; a super is a cue like any other. Our subtitle rules follow the major streaming services' Simplified Chinese guides:

- at most two lines per cue and 16 per line;
- at most 9 per second of the cue's duration, counting the whole cue (a 2.0-second cue holds at most 18);
- no commas or full stops: use a space where the line needs a pause; question and exclamation marks, quotation marks, 、 between list items and the middle dot may be used;
- a sentence that runs over several cues may be divided between them as Chinese word order needs; each cue must still read as part of that sentence.

## 8. Product stories

`product-stories.zh-CN.docx` keeps the copy deck's title block, headings and paragraphs in the same order, one Chinese paragraph for each English one. A sentence of the English that the claims register or China legal rules out is left out of its paragraph.
