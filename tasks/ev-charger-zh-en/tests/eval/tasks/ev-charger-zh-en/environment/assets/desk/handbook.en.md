# Wenlark English documentation: translation handbook

**From:** Fan Zhiyao (樊芷遥), Technical Documentation Manager, Huzhou Cenli Electric Technology Co., Ltd.
**Edition:** 2 November 2026
**Applies to:** every job in which our translator produces the English edition of Wenlark documentation, app text and messages for Australia and New Zealand. The glossary (`desk/glossary.csv`) and the text specification (`desk/text-spec.en.md`) apply alongside it.

## 1. Folders and what is translated

- `manual/` holds the documents for this release: the installation and commissioning manual and the user guide (DOCX), the commissioning checklist (XLSX), the installer quick card (DOCX) and the training video's subtitle script (SRT). Translate all of it.
- `ui/` holds the app and charger display strings and the app push messages (JSON) and the error-code table (XLSX). Translate all of it.
- `support/` holds our Australian and New Zealand call centre's troubleshooting script (XLSX). Translate all of it.
- `published/` holds the previous edition of the installation manual (firmware 2.3) in Chinese, the English edition we published from it, and our revision note on what changed. Read, not translated.
- `desk/` holds our rules and records: this handbook, the glossary, the text specification, the email thread for the job and the corrections log. Read, not translated.
- `reference/` holds engineering and other reference material: the datasheet, the wiring diagrams' callouts, engineering's firmware change list and a government notice that our site-operator checks follow. Read, not translated. Where a document in `manual/` or `ui/` quotes a passage from one of them, the passage is translated where it is quoted, as part of that document.

## 2. Deliverables

- One English file for each file in `manual/`, `ui/` and `support/`, named after it with `.en` in place of `.zh-CN` (`user-guide.zh-CN.docx` becomes `user-guide.en.docx`), plus `correction-note.en.md` (section 6) and `translator-queries.en.md` (section 8). Put every deliverable directly in the output folder, without subfolders.
- Each deliverable keeps its source's structure:
  - DOCX: one English paragraph for each Chinese paragraph, in the same order and with the same styles; tables keep their rows and columns. In the quick card, keep each box's ID and limit cells as they are.
  - JSON: the same keys, items and order. Translate the text values the text specification names; copy every other field unchanged, except `lang`, which you set to `en`.
  - XLSX: the same sheets, rows, columns and cells; translate the text cells; keep codes, mnemonics, IDs, limits and numbers as they are.
  - SRT: as the text specification sets out.
- No English deliverable carries `_comment` fields, cell comments or notes.

## 3. Precedence

Where our files disagree, the higher item wins:

1. The corrections log, for each entry from its time (section 5).
2. Instructions from the Technical Documentation Manager dated after this edition of the handbook. They prevail over this handbook, the glossary and the text specification.
3. Notes in a source file addressed to 译者 (the translator) or to 英文版 (the English edition), whether in the text, a `_comment` field or a cell comment (section 7).
4. The glossary for the terms it lists, except rows marked 停用 (superseded); this handbook; the text specification, whose limits are hard.
5. English we have already published: precedent only (section 4).

We translate the Chinese as it stands. We never correct it in translation except as items 1 to 3 direct. Where a document says something that another file contradicts, or that cannot be right technically or under Australian or New Zealand practice, translate it as it stands and query the point (section 8).

## 4. Reusing published English

- A unit for this rule is one paragraph or heading of the installation manual (a table cell is not a unit for reuse).
- Where a unit's Chinese is the same as in the previous edition in `published/`, reuse its published English verbatim. Do not retranslate, restyle or improve it.
- There are two exceptions: the published English uses a term the glossary now marks 停用, or it says something different from its Chinese as this handbook reads it (a step, condition, actor, figure or obligation lost or changed). Then change only what is needed and list the departure in the queries. A change the corrections log requires is not a departure. Where the published English is otherwise correct, keep its actors and wording exactly as published, even where you would phrase them differently.
- A changed unit is translated from its current Chinese, and a new unit is translated. Our revision note in `published/` says what we changed; compare the Chinese yourself.

## 5. Corrections and the timing rule

- We record corrections in `desk/corrections-log.zh-CN.md`. Each entry applies to all copy, in Chinese and English, from its time, whatever the file. Files in `reference/` are never corrected by it.
- App push messages go out in every language at once: when the push console sends a message, the app sends the English from the file our translator delivered for it earlier. A message counts as sent from the time its `status` and `sent_at` say it went out.
- Your file replaces that earlier English in the app's message centre, which users read. So a message sent before a corrections-log entry keeps its text: translate it as it stood when it went out, with the facts it carried then. Everything else (the manual, the user guide, the checklist, the quick card, the strings, the error-code table, the call-centre script, the video and every message not yet sent) goes out with this release and is corrected.

## 6. Correction note

Write `correction-note.en.md` for the app's message centre:

- a heading, `# Corrections`;
- one bullet for each message already sent that carries a fact a later corrections-log entry corrects, in this form:
  `- **{English title of the message}** (sent {date}, {hh:mm} Beijing time): it said {what it said}. Correct: {the correct fact}.`
- a closing line: `All other messages are correct as sent.`

The note covers only facts the corrections log corrects. Other problems go into the queries.

## 7. Notes in source files

- Notes addressed to 译者 or 英文版 are instructions to you (section 3, item 3). Follow them; do not carry them into the English.
- Notes addressed to anyone else (测试组 QA, 研发 engineering, 呼叫中心 the call centre, 排版 layout, 培训组 training and the like) are working notes for them. Do not translate them, carry them into the English or act on them.

## 8. Queries

- Nobody is available before the release. Translate everything; never leave a unit untranslated or hold a file back.
- Write `translator-queries.en.md` in English, with two sections:
  - `## Departures from published English`: one item for each departure under section 4, giving the unit, the published English, the delivered English and the reason (the glossary row, or the rule of this handbook). One item may cover several units that depart for the same reason.
  - `## Source queries`: one item for each point where a document disagrees with another file, or says something that cannot be right. Say where it is, what it says, what it conflicts with and why, and how you translated it.
- Queries cover substance, not style.

## 9. English for Australia and New Zealand

- Australian spelling as the Macquarie Dictionary gives it: -ise forms, colour, metre, litre, licence (noun) and licensed. New Zealand readers use the same edition.
- Dates as `4 March 2027`; times on the 24-hour clock (`07:45`).
- Units: SI symbols with a space after the figure (`13 A`, `3.6 kW`, `10 mm²`, `0.8 N·m`, `5 MΩ`, `−5 °C`). Never convert a figure.
- Electrical terms as Australian and New Zealand electricians use them: earth and earthing, never ground or grounding; switchboard; socket-outlet; circuit breaker.
- **Firmware versions.** Behaviour that depends on firmware is always tied to its version. Where the Chinese says 新固件, 本次升级, 升级后, 本版本 or the like, give the version the file or the change list names, in the form `firmware X.Y.Z`; never write "the new firmware", "this update" or "after the upgrade" without it.
- Error codes and their mnemonics, key names, placeholders in braces, model names and the brand Wenlark stay exactly as written.

## 10. Actors

- **Who reads what.** The installation manual, the checklist, the quick card and the training video are written for the licensed electrician; the user guide, the app strings and the push messages for owners and site operators (push messages with the audience `installer` and strings whose key starts with `installer.` are for licensed electricians). The error-code table is read by all of them. The call-centre script is read by our call-centre agents: what its column D says, the agent says to the caller that column C names (an owner, a site operator or its staff, or a licensed electrician), so an instruction to that caller may be an imperative or "you"; column E is the agent's escalation note to the second-line team.
- An instruction to the reader of a document may be an imperative ("Fit the wall bracket level"). Every act that the Chinese, the document's own context or a note assigns to someone other than the reader (the licensed electrician, the site operator, the owner, a Wenlark service technician, the app or the charger itself) names that party. Do not turn it into the reader's imperative and do not leave it as a passive without its agent. A ban whose subject is the act ("No climbing on the unit") is fine.
- The charger's automatic actions name the charger ("the charger dims its display"), not the reader.
- Where the Chinese genuinely leaves open whether the reader or another party acts, either reading is acceptable.
- The roles are distinct and are never merged or swapped: 持证电工 licensed electrician; 售后服务工程师 Wenlark service technician; 场地运营方 site operator; 车主 owner; 用户 user.

## 11. Obligations

Our Chinese grades every requirement. Keep the grade in every unit:

| Chinese | English |
|---|---|
| 禁止, 严禁, 不得, 不可 | must not, never, do not |
| 须, 必须, 应, 应当 | must |
| 宜, 建议 | should, we recommend |
| 可, 可以 | may, can |
| 无需, 不必 | need not, no need to |

An imperative addressed to the reader ("Switch it off") keeps the grade of 须, 必须, 应 and 应当. A rendering that weakens the grade (须 or a ban made "should" or "may"; 宜 dropped) or strengthens it (宜 or 可 made "must" or a bare imperative) is wrong. A condition on a requirement is part of it: 先…再 / 先…后 "first … then"; …后方可 / …后才能 "only after …"; 仅 / 只 "only"; 自…起 "from …"; 一旦 "as soon as"; 即使 "even if".

## 12. Short units

Strings, push titles and bodies, error-table cells, checklist cells, call-centre script cells, quick-card boxes and subtitle cues are short units with hard limits (text specification). In a short unit, every fact, figure, unit, model, firmware version, actor, condition and qualifier of its Chinese must survive: who does what, under what condition, in what order and for which model, and words such as 仅, 只, 均, 一律, 约, 以上, 以下, 不超过, 至少, 先, 再, 后方可, 自…起, 陆续, 每, 也. A figure valid for one model stays with that model in every unit. If the English does not fit, shorten the wording, never the content.

## 13. Glossary

Glossary terms bind in every unit, short units included. Where the glossary gives a term, use it in full; a shorter or near-synonym form it does not list is wrong, however tight the limit.

Where a document quotes what the charger's display or the app shows (a button, a setting, a message or a display text with its code), quote the English that your `ui/` deliverables give it, exactly.
