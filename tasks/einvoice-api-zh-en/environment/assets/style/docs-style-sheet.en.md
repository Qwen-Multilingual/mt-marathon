# Qichuan Developer Documentation: English Style Sheet

DR-SS-EN-02, revision 5 (July 2026) · Owner: Developer Relations, Qichuan Software (Hangzhou) Co., Ltd.

This sheet applies to all English developer content: integration guides, API references, error catalogs, changelogs, FAQs, Developer Console strings, sample code and webinar decks. Our readers are IT integrators and developers outside mainland China. Many are not native speakers of English, and many are new to the Chinese invoicing system.

## 1 Language

1. Write US English spelling and punctuation (for example authorize, behavior, color, center), in a plain, direct register. Address the reader as "you" in guides.
2. Use terminology.csv for every term, official name and UI label it lists, in every file.

## 2 Locale conventions

Represented values never change; only their presentation does.

1. Dates: in running text, tables, slide text and speaker notes, write the month name, the day and the year: July 4, 2031. Keep the ISO 8601 form (2031-07-04) only in code, inline code, JSON values other than translated text, and changelog version headings.
2. Times: use the 24-hour clock and give Beijing time with its UTC offset, for example "08:30 Beijing time (UTC+8)" or "08:30–17:30 UTC+8".
3. Numbers: use digits for figures, with a comma as the thousands separator from 1,000 upward (4,500 rows). Years, codes, IDs, version numbers and anything in code take no separator.
4. Currency: write Chinese yuan amounts as "CNY", a space and the figure: CNY 1,250.00. Do not use ¥, RMB or "yuan".
5. Units: spell units out in running text (seconds, minutes, hours, characters). Slide text and API summaries may use h, min and s.

## 3 Official names and regulations

1. Give Chinese government bodies their official English names as listed in terminology.csv.
2. Quote laws, regulations and announcements in full and faithfully, keeping their article and item numbers.
3. Cite regulations the way our approved English documentation cites them. A Chinese document number, and an e-Tax Bureau label written as §6.4 sets out, are the only Chinese text allowed in English prose.
4. In the guide, a regulatory note starts with **Regulatory basis** in place of 政策依据.

## 4 China-specific concepts

The first time a deliverable meant to be read through (the guide, the changelog and a webinar deck) mentions a concept that terminology.csv gives a gloss for, explain the concept in the same sentence or the next, using that gloss. In a deck, the explanation may go in the speaker notes of the slide where the concept first appears.

## 5 Contact details and channels

Our 400 hotline cannot be dialed from outside mainland China, and most of our international readers do not use WeChat. In English content, point readers to the support channels of the English portal instead. Write any phone number in international format (+86 …).

## 6 Code, links and on-screen text

1. Copy code blocks exactly. Translate only their comments (lines starting with # or //). Values in samples are data and stay as they are.
2. Keep every anchor (`<a id="…">`) and every link target; a link must still lead to the same section.
3. On-screen text of our own products that the Chinese marks with 【】 (pages, buttons and menu paths of Qichuan Cloud ERP and the Developer Console) is set in bold in Markdown, exactly as terminology.csv gives it or, for a Developer Console label that terminology.csv does not list, as the delivered console strings give it, with the steps of a menu path separated by " > ", for example **Account > Notification Settings**. Elsewhere, such as in JSON text and on slides, write it as plain text.
4. The online systems of the tax authorities (the e-Tax Bureau and the screens of the e-invoice service platform) have no English interface, and our readers' finance staff use them in Chinese. Write the label of each of their pages, menus, buttons and fields (marked with 【】 or quotation marks in the Chinese) in Chinese, in bold, followed by an English gloss in parentheses, for example **申报缴税** (File and Pay Taxes); separate the steps of a menu path with " > ". A whole menu path may instead take one gloss with the same number of steps, for example **申报缴税 > 我的申报** (File and Pay Taxes > My Returns). Wording printed on the invoice itself, and quoted terms that are not on-screen controls, are translated like any other text.

## 7 Translator's notes

Deliverables contain no translator's notes, comments or change marks.
