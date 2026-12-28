# Ormaris Medical: Chinese translation style guide for product safety communications

Post-Market Surveillance and Technical Publications, Ormaris Medical GmbH, with Ormaris Medical (Shanghai) Co., Ltd. Version 3, May 2026.

## 1 Readers and language

Our Chinese safety communications are read in mainland hospitals by nurses and charge nurses, biomedical engineers (医学工程部门) and the hospital's medical device adverse event monitoring officer, and are filed by our agent with the medical products administration. Write Simplified Chinese with mainland conventions. Notices, instructions for use and bulletins are formal written Chinese; display texts are as short as their fields require; subtitles are spoken Mandarin.

## 2 Terminology

- For infusion-pump concepts, use the terminology of the national standard GB 9706.224-2021, 医用电气设备 第2-24部分：输液泵和输液控制器的基本安全和基本性能专用要求 (published on the national standards information platform, openstd.samr.gov.cn).
- For regulatory concepts (recall, recall levels, the agent, adverse event monitoring and reporting, instructions for use), use the terms of the NMPA regulations: 医疗器械召回管理办法, 医疗器械不良事件监测和再评价管理办法 (extracts enclosed in reference/) and 医疗器械说明书和标签管理规定.
- Use the house glossary (glossary.en-zh.xlsx) for names, roles, keys and our document titles.
- Use one Chinese term for one concept in every file of a job: the notice, the instructions for use, the alarm list, the display texts, the card, the bulletin, the portal notices and the subtitles are read side by side.

## 3 Names on the display

- In every document, the card and the subtitles, name an alarm, menu item, softkey or status message by its Chinese display text as delivered in the same job (alarm list column C, help strings), in 【】, for example 【确认】. Write a menu path as its items in 【】 joined by >.
- The hardware keys are named as in the glossary, in 【】.
- Ormaris Service Suite and Ormaris Library Manager have English user interfaces. Keep their screen names, menu items and messages in English exactly as in the source; a Chinese explanation may follow in brackets.

## 4 Who does what

Each instruction in our communications is addressed to a group: nursing staff, the charge nurse, biomedical engineering, the medical device adverse event monitoring officer, Ormaris field service engineers or the agent. Keep the actor of every instruction. Where the English leaves the actor to a heading or to the context, the Chinese must leave it equally clear. Never move a duty to another group, and never turn a duty into an option or an option into a duty.

## 5 Figures, bounds and units

- Arabic numerals. Keep every figure, code, serial number, file name, software version and build number exactly as in the English.
- 以上 and 以下 include the figure: 5 mL/h以上 means 5 mL/h or more. Render "or above", "or more" and "at least" with 以上, 及以上, 不低于 or 至少 (or ≥); "below", "less than" and "lower than" with 低于, 小于 or 不足 (or <); "above", "more than" and "exceeds" with 高于, 大于 or 超过 (or >); "up to", "or less" and "within" with 最多, 不超过 or 以内 (or ≤).
- Units: keep the SI symbols of the English (mL, mL/h, µL, mmHg, kPa, %, °C, V, Ah). Minutes, hours and days may be written in Chinese (分钟, 小时, 天).
- Dates as 2026年10月27日; times in 24-hour form (14:00), with 北京时间 where the English names Beijing time.

## 6 Approved Chinese of revision 6

The Chinese of the instructions for use, revision 6 (software 3.1), was approved and filed with the product registration. Revision 7 changes only some paragraphs of chapters 4, 7 and 9.

- Reuse the approved Chinese word for word for every paragraph, step, table cell and note whose English is unchanged in revision 7.
- In reused text, change only terminology that does not follow section 2; change it everywhere it occurs, and list each change in the query log.
- Translate new and changed text afresh, in the terminology of section 2.

## 7 Punctuation and format

- Full-width punctuation in Chinese text (，。；：？！、（）). Quotation marks may be “” or 「」.
- Keep the structure of every file: headings and their numbering, numbered steps, tables and their columns, keys and fields. The display text specification, the card layout sheet, the channel rules and the subtitle specification set the limits of their fields; a translation that does not fit is condensed by the translator, never cut.

## 8 Queries

Translate the source as it stands; do not correct the source in the translation. Write the query log, translator-queries.en.md, in English, with two sections:

- `## Changes to approved Chinese`: each terminology change in reused text: the term, the approved Chinese, the new Chinese and the reason.
- `## Queries`: numbered; for each, the file and location, the English, the issue, why it matters to the reader, and how you translated it meanwhile.
