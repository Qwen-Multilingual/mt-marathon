# Platform and label specification: Chinese copy

Quenby Hill Wines and Lanli Wines (Shanghai) Co., Ltd. · E-commerce, labels and events · Version 4, October 2026
Applies to the Chinese listings, back labels, tasting cards, distributor deck, WeChat posts and video subtitles. The handbook, the glossary and the claims register apply in full inside every limit.

## 1. Counting rule

All limits are in units, the way the platform back ends, Lanli's label templates, the slide and card templates and the video player measure text. Every character counts 1 unit: Chinese characters, full-width punctuation, Chinese quotation marks, ℃, ％, ·, ≤, dashes, ¥ and every other character outside printable ASCII. Printable ASCII characters (Latin letters, digits, ASCII punctuation and symbols such as % and /) count ½ unit, and so does every space, of any kind. Line breaks are not counted. Add up the field; the total must not exceed the limit.

*Example:* `适饮温度6–8 ℃` is 适饮温度 (4) + `6` (½) + – (1) + `8` (½) + space (½) + ℃ (1) = 7½ units.

## 2. Tmall and JD listings (`listings.zh-CN.json`)

2.1 The same JSON structure as the English file: the same keys in the same order, the same items and replies in the same order, `sku`, `platforms`, `id`, `topic`, `bullet_limits` and `max_units` copied unchanged, and `locale` set to `zh-CN`. Fields whose names begin with an underscore are not delivered.

2.2 `title`: at most 30 units on both platforms (the platforms' 60-byte title field). `description` has no limit.

2.3 Each item's `bullets` are shown as selling-point lines in fixed slots of the product page template. The store back end writes each slot's limit, in order, into the item's `bullet_limits`; the platforms cut a bullet at its limit without warning.

2.4 `service_replies` are quick replies our store team sends in the store chat. Each reply's limit is its `max_units`; the chat tool rejects a longer reply.

2.5 Bullets and replies are shown on their own, without the title or the product name around them.

## 3. Back labels (`back-labels.zh-CN.xlsx`)

3.1 The Chinese goes in column F of the same row; columns A to E and every other cell stay as they are. Each row is one text area of Lanli's back-label template at a fixed type size, and column E gives its limit. The printer's plate cannot take more.

3.2 Product name rows: the wine's name, its Chinese type (…干红葡萄酒, …干白葡萄酒 or …半干白葡萄酒, as the glossary maps the tech sheets' Style column) and its vintage as N年份.

3.3 Alcohol and volume rows: exactly `酒精度：N%vol` and `净含量：750mL`, with N as one decimal. The Australian standard-drinks statement is an Australian requirement and is not carried on the Chinese back label (it stays on the Australian label).

3.4 Origin rows begin `原产国：澳大利亚。`

3.5 A comment in the kit that is addressed to the printer or the designer is for them. Do not carry it into the Chinese kit.

## 4. Tasting cards (`tasting-cards.zh-CN.pptx`)

4.1 The cards are printed on A6 stock for Lanli's sommeliers at trade tastings, one card per wine. The Chinese file has the same slides in the same order, each with the same named boxes (Title, Line, Notes, Serve, Talk). The boxes have fixed type sizes and do not shrink. Do not add, merge, split or rename boxes.

4.2 Limits per card and box, in units:

| Card | Wine | Title | Line | Notes | Serve | Talk |
|---|---|---|---|---|---|---|
| 1 | Eden Valley Riesling 2025 | 11 | 18 | 25 | 43 | 30 |
| 2 | Kalgrove Off-Dry Riesling 2025 | 15 | 19 | 20 | 31 | 38 |
| 3 | Eden Valley Pinot Gris 2025 | 11 | 18 | 24 | 43 | 30 |
| 4 | Eden Valley Chardonnay 2024 | 11 | 18 | 17 | 43 | 39 |
| 5 | Stockroute Shiraz Cabernet 2023 | 15 | 27 | 21 | 43 | 35 |
| 6 | Ferrier's Block High Eden Shiraz 2022 | 18 | 29 | 32 | 43 | 37 |

## 5. Distributor deck (`distributor-deck.zh-CN.pptx`)

5.1 Lanli's deck template: the same slides in the same order, each with the same named boxes (Title, Body, Callout) and its presenter notes. Font sizes are fixed for the showroom screens and text does not shrink. Do not add, merge, split or rename boxes, and do not move box text into the notes or into another box. A Body keeps as many lines as the English Body; its limit counts all its lines together. Presenter notes have no limit.

5.2 Limits per slide and box, in units (— means the slide has no such box):

| Slide | Title | Body | Callout | Body lines |
|---|---|---|---|---|
| 1 | 10 | 30 | — | 2 |
| 2 | 12 | 54 | 14 | 3 |
| 3 | 5 | 52 | — | 4 |
| 4 | 6 | 44 | 31 | 2 |
| 5 | 8 | 47 | 18 | 2 |
| 6 | 5 | 41 | 22 | 2 |
| 7 | 6 | 61 | 12 | 3 |
| 8 | 14 | 57 | 22 | 3 |
| 9 | 3 | 56 | 12 | 2 |
| 10 | 7 | 60 | 15 | 3 |
| 11 | 5 | 64 | 12 | 3 |
| 12 | 5 | 62 | 12 | 3 |

## 6. WeChat posts and invitations (`wechat-posts.zh-CN.md`)

6.1 The same posts in the same order. Each post keeps its front matter (between `---` lines) with every key and value unchanged except `lang`, which becomes `zh-CN`; then the lines `**Title:** …` and `**Digest:** …`, then the body paragraphs.

6.2 The share card that WeChat shows in chats and the subscription feed shows the title and the digest only, and cuts each at the post's `title_max` and `digest_max` in its front matter. Lanli's layout tool writes those limits when it books the post.

6.3 The body has no limit.

## 7. Video subtitles (`winemaker-video.zh-CN.srt`)

7.1 Keep every cue's number, start and end. Do not merge, split, add or drop cues.

7.2 At most 2 lines per cue and 16 units per line.

7.3 Reading speed: at most 5 units per second (all units of the cue's lines divided by its duration, end minus start, in seconds). The video is watched on phones in WeChat, often with the sound off.

7.4 Where one spoken sentence runs over several cues, its words may move between those cues as Chinese word order needs, provided every fact, figure, wine, vintage, actor and condition stays within that sentence's cues and each cue keeps its limits.

7.5 No speaker labels and no bracketed notes such as [music].
