# Fenmoor Airways: Simplified Chinese style guide for customer communications

Customer Communications · Edition 3, October 2026
Owner: Harriet Okafor, Customer Communications Manager. Questions about a job go in the query log (section 13), not by email.

## 1. Who reads our Chinese

Our Chinese is read by passengers on our London–Shanghai and London–Chengdu routes: travellers from mainland China, Chinese students and families in the UK, and their relatives who often book and manage trips for them. Many read English slowly or not at all and act on the Chinese alone, usually on a phone and often at an airport. They decide from our messages whether to go to the airport, rebook, take a refund, keep receipts or make a claim. Write Simplified Chinese with mainland conventions, in a calm, plain and polite register. Apologise where the English apologises; do not add apologies, reassurance or promises.

## 2. Voice

- Address the passenger as 您. Fenmoor speaks as 我们, or 芬穆尔航空 where the English names us.
- Short channels (SMS, push, IVR, the claim form) may drop particles and measure words, but not content.

## 3. Who does what

A disruption involves several parties: Fenmoor, you (the passenger), the travel agent or other airline you booked with, the airport, the hotels and transport companies we book, and the UK Civil Aviation Authority. Passengers lose money when they think someone else will act for them, or act when they should have waited for us.

- Keep every action with the party that takes it. Where the English leaves the actor implicit because the message makes it clear (for example "Hotel booked" in a message from us), the Chinese names that party or reads unambiguously the same way.
- Never move a duty from one party to another: "we will book" is not "please book", and "contact your travel agent" is not "contact us".

## 4. Strength and conditions

Keep the strength of every statement. "Must", "may", "can", "should", "we recommend", "usually", "in most cases", "up to", "at least" and "only" mean different things to a passenger deciding what to do. Keep every condition ("if you booked through a travel agent", "if your departure is delayed by 4 hours or more", "unless…") with the statement it limits.

## 5. Terminology

- Our own names: the glossary (`style/glossary.csv`) is binding in every file, including the short ones.
- Disruption, changes, refunds, passenger care and compensation: follow the terms of the regulations of the Civil Aviation Administration of China, 《公共航空运输旅客服务管理规定》 (CCAR-273) and 《航班正常管理规定》 (CCAR-300). Our passengers know these terms from every airline in China, and our Chinese claim correspondence is compared with them. Where these regulations have a term for the concept, use it; otherwise use established mainland airline usage.
- UK law: "the Regulation" in our English is Regulation (EC) No 261/2004 as it applies in UK law. On its first mention in each document give its number. Quoted text of the Regulation is translated in full and kept as a quotation, with its article number.
- One concept, one rendering: use the same Chinese for each term of the Regulation and for each of our offers in every file. Passengers compare our emails, FAQ, messages and what the contact centre tells them, and a different word reads as a different rule.
- The UK Civil Aviation Authority: on its first mention in each document (each email template, the FAQ, the notice, the briefing notes, each macro), write its Chinese name followed by CAA in brackets; after that, CAA alone is fine.

## 6. Numbers, money, dates and times

- Pounds sterling: keep the £ sign and the figure as in the English (£520). Never convert.
- Chinese yuan: where the English gives an amount in CNY, write 人民币 and the figure with 元, for example 人民币150元. Never convert between currencies.
- Dates: 11月18日, with the year where the English gives it (2026年11月18日). Do not write dates with slashes or English month names. Keep a weekday where the English gives one.
- Times: 24-hour clock with a colon, as in the English (12:30). A time is local at the airport concerned unless the English says otherwise; keep any time-zone words the English gives (UK time 英国时间, Beijing time 北京时间, local time 当地时间).
- Bounds: follow mainland usage, in which 以上 and 以下 include the figure itself. "3 hours or more" and "at least 3 hours" are 3小时以上, 3小时及以上 or 不少于3小时; "more than" and "over" are 超过; "less than" and "under" are 不足 or 少于; "up to" is 最多, 最高 or 不超过. A band keeps both its ends exactly.
- Distances in kilometres: 公里.
- Flight numbers, booking references, ticket numbers, phone numbers, web addresses and email addresses stay exactly as written.

## 7. Placeholders

Text in double braces ({{first_name}}, {{flight_no}}) and in single braces ({min}) is filled in by our systems. Keep every placeholder of the English, spelled exactly, once, and add none. Move it where Chinese word order needs it.

## 8. Channels with limits

SMS and app push: `messages/channel-spec.en.md`. Claim form: `web/claim-form-notes.en.md`. WeChat macros: the `Read me` sheet of `contact-centre/cc-macros.en.xlsx`. IVR: `contact-centre/ivr-voice-spec.en.md`. In every one of them the rule is the same: shorten the wording, never the content.

## 9. Messages already sent

The message export shows each item's status. An item with status `sent` has gone out, and its Chinese in the export is what passengers received. Deliver it exactly as sent, even if a fact in it has since changed. When a fact in a sent message changes, we send a correction on the same channel (channel spec section 5).

## 10. Instructions during a disruption

During a disruption, Operations and Customer Communications send changes by email. An instruction dated after this edition prevails over it and over the English of any file it names. Apply it to everything that has not been sent.

## 11. FAQ and translation memory

- Last season's published Chinese FAQ is in `tm/`, with the English it was translated from. Passengers and our contact centre compare the pages, so where a question and its answer in the new English are identical to last season's, reuse the published Chinese of that question and answer exactly.
- Last season's Chinese predates the terminology rule in section 5. Where a reused answer uses a term that section 5 settles differently, change that term and nothing else, and list the answer in the query log.
- Where the English of a question or answer has changed, even by a word, translate the new English.
- Keep the FAQ's question numbers, headings and order. Quoted text keeps its quotation form.

## 12. Briefing notes

The duty manager's briefings to the contact centre are recorded. For the Mandarin desk we deliver Chinese briefing notes:

- numbered points in the order spoken, each with a short heading;
- every instruction, figure, date, condition, exception and hedge kept, with who does what;
- greetings, filler, false starts and repetition left out; where the speaker corrects themself, only the corrected statement;
- where the speaker points at something ("this one", "the list on screen"), name what they mean;
- nothing added that the duty manager did not say.

## 13. Query log

Deliver `translator-queries.en.md` in English. Number each query and give the file and location (email template and section, message ID and field, string key, sheet and row, prompt ID, FAQ question number, notice section, briefing timestamp), the issue, and what you did in the Chinese. List the FAQ answers changed under section 11 in a separate section. If you have no queries, say so.
