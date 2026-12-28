# Tamsett equity communications: Simplified Chinese style guide

Global Equity Plans team · Edition 3, October 2026
Owner: Dana Whitcombe. Questions go in the query log (section 12).

## 1. Readers and register

Our Chinese equity materials are read by employees of Tamsett Silicon Technology (Shanghai) Co., Ltd. (Tamsett Shanghai) in Shanghai and Beijing: engineers, managers and support staff. Many read English well, but they act on the Chinese: they accept awards, enrol, sell shares and plan their tax from it. Write Simplified Chinese for mainland readers, in a clear, direct and courteous register. Address the employee as 您.

## 2. Terminology authority

Employees check our Chinese against what Payroll, the bank and the tax authority tell them, so legal and regulatory terms follow the Chinese of the rules themselves:

- foreign-exchange registration and the parties to it: the State Administration of Foreign Exchange's notice on foreign-exchange administration of domestic individuals' participation in equity incentive plans of overseas-listed companies (Huifa [2012] No. 7);
- individual income tax: the Individual Income Tax Law of the PRC and the Ministry of Finance and State Taxation Administration notices on individual income tax on equity incentives, including their current notice on separate taxation;
- plan mechanics that those texts do not cover: established mainland usage for listed-company equity incentives, as in the CSRC Measures for the Administration of Equity Incentives of Listed Companies and the equity incentive chapter of the Shanghai Stock Exchange STAR Market Listing Rules.

Where our published Chinese (section 6) or a term list differs from these, these prevail.

## 3. Plan terms

The same plan terms recur in every file: vest, grant date, fair market value, sell-to-cover, offering period, offering date, purchase period, purchase date, lookback, contribution, enrolment, withdrawal, blackout period, trading window, Designated Insider, pre-clearance. Use one Chinese rendering for each term in every file, including short texts, and keep look-alike terms distinct (an offering period is not a purchase period; a blackout period is not a trading window). Use the rendering in our published Chinese FAQ (section 6) unless section 2 settles the term otherwise. `style/glossary.csv` lists our names and fixed forms.

## 4. Who does what

Equity communications involve several parties: Tamsett (the Global Equity Plans team and the Compensation Committee), Tamsett Shanghai (the employer, the withholding agent and the domestic agent for foreign exchange), the agent bank, Pellbrook (and, until the move, Ashcombe), Corporate Legal and the employee. A reader must always be able to tell who sells, who withholds, who refunds, who converts, who decides and who must act by a deadline. Where the English leaves the party to the context, name it in the Chinese. Never move a duty, a payment or a decision to another party.

## 5. Strength, conditions and bounds

- Keep the strength of the English: must, may, cannot, normally, expected, about, may differ, can't promise.
- Keep every condition (if, unless, only if, until, provided) and every time limit.
- Bounds: "at least" 至少 or 不少于; "at most", "up to", "no more than" 至多, 最多 or 不超过; "more than", "over" 超过; "lower than", "below" 低于. 以上 and 以下 include the figure itself, so use them only for inclusive bounds, never for "more than" or "below".

## 6. Our published Chinese FAQ

`tm/` holds last year's English FAQ and the Chinese we published from it. Where a heading or paragraph of the new FAQ is identical to one in last year's English (question numbers aside), reuse our published Chinese unchanged: employees compare the two editions, and a changed sentence makes them think the rule changed. The only change allowed in a reused heading or paragraph is to bring a term into line with section 2; list each heading or paragraph where you do this in the query log. Where the English has changed, even by one word, translate the new English.

## 7. Names, numbers, dates and money

- Keep in English: Tamsett, Tamsett Shanghai, Pellbrook, Ashcombe, Pellbrook Online, Pellbrook Mobile, Form W-8BEN (W-8BEN表格), TMSX, email addresses, web addresses, telephone numbers, merge fields in guillemets («First_Name») and placeholders in braces ({date}).
- Pellbrook Online is localised from the string export in `broker/`. Where our documents and reminders name a Pellbrook Online menu, page, heading or button that the export contains, use its Chinese exactly as you deliver it in `portal-strings.zh-CN.json`, so that employees find what they read. Screens that are not in the export stay in English, as Pellbrook shows them.
- Dates: 2027年1月15日; ranges 2026年11月14日至22日. Short texts may drop the year where the English drops it. Never add a weekday the English does not give.
- Times: 24-hour clock, time zone first: 美国太平洋时间23:59, 美国东部时间16:00, 北京时间18:00.
- Deadlines in full documents (grant notice, enrolment guide, FAQ, transition guide, China Supplement): where the English gives a deadline or cut-off in US time only, add the Beijing time in brackets after it, for example 美国东部时间2026年11月13日16:00（北京时间11月14日5:00）. Short texts give the time as the English does.
- Money: 25美元, 0.02美元, 人民币6,000元. Do not leave USD, RMB or $ in Chinese text. Percentages: 85%, 6.25%.

## 8. Full documents

Grant notice, enrolment guide, transition guide and China Supplement are Word documents; the FAQ is Markdown. Keep the headings, paragraphs, numbered steps and tables of the English, in the same order: one Chinese paragraph for each English paragraph. Quoted text from the US Securities and Exchange Commission or the IRS is translated in full and kept as a quotation. Keep the merge fields of the grant notice exactly as written.

## 9. Short texts

Portal strings follow Pellbrook's string specification (`broker/portal-string-spec.en.md`); reminders follow our channel specification (`reminders/channel-spec.en.md`); slides follow the town-hall template (`townhall/slide-template.en.md`). Each gives the limits and how to count them. In every short text, shorten the wording, never the content.

## 10. Vesting illustration

Translate the text cells (labels, notes, headings and the Read me sheet). Keep sheet names, formulas, numbers and cell positions exactly as they are; the workbook must still calculate.

## 11. Town-hall Q&A summary

We publish a written Chinese summary of the questions and answers with the recording (`townhall-qa-summary.zh-CN.md`); the slides cover the presentation itself.

- Give every question in the order asked, numbered Q1, Q2 and so on, with the asker as the moderator introduced them, and the speaker or speakers who answered.
- Summarize, do not transcribe: leave out greetings, filler, false starts and repetition. Keep everything the speakers committed to, declined to commit to or hedged, every figure, date, condition and exception, and who does what.
- Where a speaker corrects themselves, give only the corrected statement. Where a speaker points at something ("this one", "that date"), say what they meant.
- The summary records what was said on the day. If a later decision changes an answer, keep the answer as given and add a line directly under it, starting 更新：, with the new fact.

## 12. Items already sent and corrections

Some reminders have already gone out (status `sent`). Their Chinese is what employees received: do not change it, even if a fact in it has since changed. Changes that reach us after a reminder has gone out apply to everything not yet sent or published.

## 13. Query log

Deliver `translator-queries.en.md` in English, with two sections: `## Departures from the published Chinese` (section 6) and `## Questions on the English`. For each query give the file and location (section, question, key, item and field, slide, sheet and cell), the issue and what you did in the Chinese. If a section has nothing in it, write "None".
