# Platform specification: Chinese launch materials

**From:** Beiyu digital team. Version 2, October 2026.
**Applies to:** the Chinese launch deck, configurator strings, showroom film subtitles and social posts. The claims sheet applies in full, inside every limit.

## 1. Counting rule

All limits are in units. Every character counts 1 unit, including Chinese characters, full-width punctuation, Chinese quotation marks, ％, ¥, °, the middle dot and dashes. Printable ASCII characters (Latin letters, digits, ASCII punctuation and symbols such as % and /) count ½ unit, and so does every space, of any kind. Line breaks are not counted. Placeholders such as `{price}` count as written. Add up the field; the total must not exceed the limit.

*Example:* `电量40%，约2小时` is 电量 (2) + `40%` (1½) + ， (1) + 约 (1) + `2` (½) + 小时 (2) = 8 units.

## 2. Launch deck

The Chinese deck uses HQ's template unchanged: the same slides in the same order, each with the same named boxes (Title, Body, Callout, Footnote) and its speaker notes. Font sizes are fixed for the showroom screens and text does not shrink to fit. Do not add, merge, split or rename boxes, and do not move box text into the notes or into another box.

Each slide has its own layout in the template: every box is sized for that slide at its fixed font size (Title 32 pt, Body 22 pt, Callout 26 pt, Footnote 12 pt), so each slide's Body and Callout limits follow its layout. The table gives each box's limit in units and its width (for a Body box, the width of one of its lines). A Body box keeps as many lines as the English box; its limit counts all its lines together. A line may wrap inside its box: the width column describes the layout and is not a limit per line; only each box's total limit applies. A dash means the slide has no such box.

| Slide | Body lines | Title (units / box cm) | Body (units / box cm per line) | Callout (units / box cm) | Footnote (units / box cm) |
|---|---|---|---|---|---|
| 1 | 1 | 14 / 16.3 | 10 / 8.3 | 10 / 9.7 | — |
| 2 | 3 | 14 / 16.3 | 37 / 10.6 | — | — |
| 3 | 3 | 14 / 16.3 | 37 / 10.6 | 11 / 10.6 | — |
| 4 | 3 | 14 / 16.3 | 46 / 12.9 | 10 / 9.7 | — |
| 5 | 3 | 14 / 16.3 | 74 / 19.9 | — | 30 / 13.2 |
| 6 | 3 | 14 / 16.3 | 49 / 13.7 | 13 / 12.4 | — |
| 7 | 3 | 14 / 16.3 | 67 / 18.4 | — | 30 / 13.2 |
| 8 | 3 | 14 / 16.3 | 49 / 13.7 | 10 / 9.7 | — |
| 9 | 3 | 14 / 16.3 | 38 / 10.6 | 11 / 10.6 | — |
| 10 | 3 | 14 / 16.3 | 48 / 12.9 | 10 / 9.7 | — |
| 11 | 3 | 14 / 16.3 | 48 / 12.9 | — | — |
| 12 | 3 | 14 / 16.3 | 44 / 12.1 | 10 / 9.7 | — |
| 13 | 3 | 14 / 16.3 | 49 / 13.7 | 10 / 9.7 | — |
| 14 | 3 | 14 / 16.3 | 44 / 12.1 | — | — |
| 15 | 3 | 14 / 16.3 | 36 / 9.8 | 14 / 13.3 | — |
| 16 | 3 | 14 / 16.3 | 50 / 13.7 | 10 / 9.7 | — |
| 17 | 3 | 14 / 16.3 | 60 / 16.0 | — | — |
| 18 | 3 | 14 / 16.3 | 39 / 10.6 | — | — |
| 19 | 3 | 14 / 16.3 | 46 / 12.9 | 14 / 13.3 | — |

Speaker notes have no limit and are translated in full.

## 3. Configurator strings

`configurator.zh-CN.json` keeps the English file's keys, their order and every placeholder; set `locale` to `zh-CN`. Each string has a fixed slot in the page template, and the site cuts a longer string at its limit. Limits in units; `legal.*` strings sit in the legal footer and have no limit.

| Key | Limit | Key | Limit |
|---|---|---|---|
| `brand.tagline` | 12 | `offer.tooltip` | 48 |
| `nav.versions` | 8 | `offer.credit` | 27 |
| `nav.charging` | 8 | `order.reserve.label` | 8 |
| `nav.order` | 8 | `order.reserve.tooltip` | 27 |
| `version.core.name` | 14 | `order.confirm.label` | 8 |
| `version.core.summary` | 21 | `order.confirm.tooltip` | 31 |
| `version.reach.name` | 14 | `order.confirm.dialog` | 20 |
| `version.reach.summary` | 21 | `order.delivery.tooltip` | 24 |
| `version.awd.name` | 14 | `order.cancel.toast` | 19 |
| `version.awd.summary` | 31 | `order.summary.title` | 14 |
| `version.price` | 12 | `order.summary.total` | 12 |
| `version.compare.label` | 8 | `testdrive.label` | 8 |
| `feature.heatpump.name` | 14 | `testdrive.toast` | 27 |
| `feature.heatpump.tooltip` | 30 | `testdrive.tooltip` | 32 |
| `feature.vaka.name` | 14 | `tradein.tooltip` | 31 |
| `feature.vaka.tooltip` | 49 | `feature.battery.tooltip` | 44 |
| `feature.vaka.toast` | 20 | `feature.v2l.tooltip` | 30 |
| `feature.onepedal.name` | 14 | `app.key.name` | 14 |
| `feature.onepedal.tooltip` | 27 | `app.key.tooltip` | 26 |
| `feature.precondition.name` | 14 | `app.key.toast` | 20 |
| `feature.precondition.tooltip` | 26 | `app.health.tooltip` | 29 |
| `feature.dc.name` | 14 | `service.book.label` | 8 |
| `feature.dc.tooltip` | 59 | `service.tooltip` | 34 |
| `feature.ac.tooltip` | 38 | `winter.departure.tooltip` | 36 |
| `feature.roof.tooltip` | 23 | `trip.planner.tooltip` | 38 |
| `feature.ota.tooltip` | 34 | `charger.busy.toast` | 22 |
| `feature.wheels20.tooltip` | 20 | `app.precondition.label` | 8 |
| `feature.awd.tooltip` | 28 | `feature.chargelimit.tooltip` | 28 |
| `feature.frunk.tooltip` | 18 | `feature.passport.tooltip` | 24 |
| `offer.banner` | 21 | `warranty.tooltip` | 34 |

## 4. Showroom film subtitles

`showroom-film.zh-CN.srt` keeps every cue of the English file, with the same number, start and end. One line per cue, at most 16 units, and no more than 5 units per second of the cue's duration (a cue of 2.4 s holds at most 12 units). No brackets, translator's notes or explanations in brackets. A sentence that runs over several cues may be divided between them as Chinese word order needs; each cue must still read as part of that sentence.

## 5. Social posts

The same post runs on every platform it lists, so the limits are those of the strictest platform:

| Field | Limit | Shown as |
|---|---|---|
| `headline` | 14 units | cover text and Xiaohongshu note title |
| `short` | 36 units | the first line shown in the feed and on the Douyin video |
| `long` | 90 units | the post body, shown in full without "more" |

`social-posts.zh-CN.json` keeps the English file's structure: the same top-level keys, the same posts in the same order, and in each post the same keys, with `id`, `phase`, `platforms`, `published_at` and `scheduled_for` copied unchanged and `locale` set to `zh-CN`. Only `headline`, `short` and `long` are translated. A post that has already been published is handled as the localisation handbook (section 5) sets out.
