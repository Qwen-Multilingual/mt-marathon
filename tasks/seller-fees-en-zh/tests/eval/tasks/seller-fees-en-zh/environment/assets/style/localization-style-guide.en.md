# Wrenfield Market: Simplified Chinese localization style guide

Seller Communications · Localization · Edition 4, September 2026
Owner: Lena Ostrowski (Seller Communications). Questions go in the query log (section 11), not by email.

## 1. Who reads our Chinese

Our Chinese copy is read by sellers based in mainland China: factory brands, trading companies and the small teams that run their Wrenfield accounts. Most read English slowly or not at all, and many act on the Chinese alone, often from the Seller Portal app on a phone. They budget, price and ship on what we tell them. Write Simplified Chinese for mainland readers, in the plain, direct register of a platform talking to its business customers: polite, never chatty, never promotional.

## 2. Voice

- Address the seller as 您. Wrenfield speaks as 我们 (or "Wrenfield" where the English names us).
- Keep who does what as the English has it. Fees, policies and documents involve several parties: Wrenfield, you (the seller), the carrier, the buyer, testing laboratories, the CPSC and US Customs. A reader must always be able to tell which of them acts, pays or decides.
- Keep the strength of the English: "must", "may", "can", "should", "we recommend", "in most cases", "up to", "at least", "only" all mean something to a seller planning costs.

## 3. Terminology

- The glossary (`style/glossary.csv`) is binding for every term it lists, in every file, including short texts. Use the form in the `zh-CN` column. A row with status `superseded` shows a form we no longer use; do not use it.
- US legal and regulatory terms that the glossary does not list (CPSC, CBP, FTC and their rules): use the Chinese that the agency itself uses in its Chinese-language publications where one exists; otherwise use established mainland compliance usage. On the first mention in each help page, the announcement and the Q&A summary, give the English abbreviation or name in brackets after the Chinese, for example 儿童产品证书（CPC）.
- Names of US laws, rules and CFR citations keep their citation form (16 CFR 1110.13, CPSA) as written.
- Our own names: Wrenfield and Seller Portal stay as the glossary gives them.

## 4. Numbers, money, units and dates

- Money is in US dollars. Write amounts as the English does ($0.50, $112.30). Ranges of amounts: $0.50–$2.75.
- Keep US units and write them in Chinese: 磅 (lb), 盎司 (oz), 英寸 (in), 立方英尺 (cubic foot). Do not convert to metric.
- Rates keep their basis: per unit 每件, per cubic foot per month 每月每立方英尺, per order 每笔订单, per returned unit 每件退货. A rate without its basis is a different rate.
- Dates: 2027年4月8日; a range 2026年11月20日至2027年2月3日; month names never abbreviated. Short texts (SMS, push, fee table, slides) may drop the year when the English drops it. Times keep their time zone (太平洋时间, 北京时间).
- Size tiers, age bands and weight bands keep their bounds exactly: "4 oz or less" 4盎司及以下, "2+ to 5 lb" 超过2磅至5磅, "91–120 days" 91–120天.

## 5. Help centre pages and translation memory

- Our Chinese help centre already has pages for most of these topics. `tm/help-centre-tm.csv` holds the current approved Chinese, sentence by sentence, with the English each sentence was translated from.
- Where a sentence of the new English is identical to a TM English sentence, reuse the TM Chinese exactly. Sellers compare pages, and a changed sentence makes them think the rule changed. The only change allowed in such a sentence is to replace a term the glossary now marks superseded; list each sentence where you do this in the query log.
- Where the English of a sentence has changed, even by one word, translate the new English; do not adapt the old Chinese by guesswork.
- Keep each page's ID line (`Page ID: HC-…`) and the page order. Headings, lists, tables and quoted rule text follow the English structure.
- Quoted US rule text (blockquotes citing the CFR, the CPSC or the FTC) is translated in full and kept as a quotation, with its citation.

## 6. Fee table

The Seller Portal fee table is imported from `fees/fee-table.en.xlsx`. Its `Read me` sheet gives the import rules and the column limits. A fee line is often the only thing a seller reads before pricing a listing: shorten the wording, never the content.

## 7. Notifications, push and SMS

`notifications/channel-spec.en.md` gives the limits and counting rules for the message center, app push and SMS. The same rule as the fee table applies: shorten the wording, never the content.

## 8. Webinar slides and Q&A summary

- Slides: translate every text box and the speaker notes. Box limits are in `webinar/slide-template.en.md`.
- Q&A summary: we publish a written Chinese summary of each live Q&A with the recording. Give every question and its answer, in the order asked, numbered Q1, Q2 and so on, each with the asker's role as the moderator gives it and the presenter who answered. Summarize, do not transcribe: leave out greetings, filler, false starts and repetition, but keep everything the presenter actually committed to or declined to commit to, every figure, condition, exception and hedge, and who does what. Where a presenter corrects themselves, give only the corrected statement. Where a presenter refers to something on screen ("this one", "the line here"), name what they meant. Do not add answers or reasons the presenter did not give.
- The summary records what was said at the session. If a later decision changes an answer, keep the answer as given and add an update note directly under it, starting 【更新】, with the new fact.

## 9. Items already sent

Our notification export shows each item's status. An item with status `sent` has gone out; its Chinese in the export is what sellers received. Do not change the Chinese of a sent item, even if a fact in it has since changed; deliver it exactly as sent. When a fact in a sent item changes, we send a correction on the same channel(s) as the sent item, as instructed in the request that tells you about the change.

## 10. What not to translate

Item IDs, page IDs, fee IDs, placeholders in braces ({store_name}), URLs, email addresses, CFR citations, the name Wrenfield, and CPSC (after its first mention; see section 3).

## 11. Query log

Deliver `translator-queries.en.md` in English. Number each query and give the file and location (page ID and heading, sheet and cell, item ID and field, slide, transcript question), what the issue is and what you did in the Chinese. Put departures from the TM (section 5) in their own section. If you have no queries, say so.
