# Channel specification: Chinese text in Thornquay People and the onboarding videos

Thornquay Consulting Engineers Ltd · HR Systems · Version 4 · 1 September 2026

This specification sets the limits for Chinese text that our systems display: the key-terms table, which the HR system prints as the candidate's summary card; the strings of the Thornquay People portal and its e-signature envelope; and the subtitles of onboarding videos. The limits below are hard limits of the frames that show the text: our systems cut off anything beyond a limit without warning. A limited field must still keep every figure, date, period, condition, exception and party of its English: shorten the wording, never the content.

## 1. Counting rule

1.1 Every Chinese character and every full-width character, including full-width punctuation such as ，。：；、？！（）《》“”, counts 1.

1.2 Every half-width character counts 0.5: Latin letters, digits, half-width punctuation and symbols (including £, % and @), and spaces of any kind.

1.3 Line breaks are not counted. A placeholder in braces counts as written, braces included, under the same rule.

1.4 Totals are compared with the limit as they stand, without rounding.

1.5 Example. `{n}份文件待签，截止12月9日。` counts 14: `{n}` (1.5), 份文件待签 (5), ， (1), 截止 (2), 12 (1), 月 (1), 9 (0.5), 日 (1) and 。 (1).

## 2. Key-terms table (`key-terms.*.xlsx`)

2.1 The Chinese workbook keeps the English workbook's sheet and cell positions: the header row and one row per ID, in the same order. Column A (ID) is copied exactly; columns B (Topic), C (Party) and D (Summary) are translated.

2.2 The HR system prints the table as a fixed-layout summary card (A5, two columns, 9 pt Chinese type). The card template gives each row its own text frame, sized by HR Systems when the template was set up for each row's English summary; frames cannot grow, because the rows are laid out to fit the card exactly. Each Topic frame holds at most 8 units and each Party frame at most 6 units.

2.3 Each Summary frame holds at most the number of units in this table:

| ID | Topic (English) | Summary limit |
| --- | --- | --- |
| KT-01 | Employer and sponsor | 34 |
| KT-02 | Job | 53 |
| KT-03 | Start date | 45 |
| KT-04 | Probation | 42 |
| KT-05 | Salary | 46 |
| KT-06 | Hours and office | 34 |
| KT-07 | Holiday | 38 |
| KT-08 | Notice | 42 |
| KT-09 | Certificate of sponsorship | 42 |
| KT-10 | Visa application | 36 |
| KT-11 | Visa costs | 37 |
| KT-12 | Right to work | 39 |
| KT-13 | Address and contacts | 43 |
| KT-14 | Immigration status | 41 |
| KT-15 | Second job | 44 |
| KT-16 | Work location | 33 |
| KT-17 | Unpaid leave | 38 |
| KT-18 | Unauthorised absence | 40 |
| KT-19 | Reporting changes | 37 |
| KT-20 | Leaving | 40 |
| KT-21 | Length of permission | 41 |
| KT-22 | Conditions of permission | 44 |
| KT-23 | Relocation support | 44 |
| KT-24 | What you repay | 39 |
| KT-25 | How much you repay | 53 |
| KT-26 | When you repay nothing | 49 |
| KT-27 | How you repay | 42 |
| KT-28 | Language | 31 |
| KT-29 | Change of job | 32 |
| KT-30 | Working abroad | 25 |
| KT-31 | Family | 38 |
| KT-32 | HR contact | 40 |
| KT-33 | Visa decision | 38 |

## 3. Portal and envelope strings (`portal-strings.*.json`)

3.1 The Chinese file keeps the structure of the English file: the same top-level keys in the same order, with `portal`, `release` and `_comment` copied unchanged and `locale` set to `zh-CN`; the strings in the same order, each with the same `key` and `sent_at` as in the English and its `text` translated.

3.2 Placeholders in braces (`{first_name}`, `{days}`) are filled in by the portal. Copy each one exactly, once, in the same string; its position in the sentence may change.

3.3 Each string sits in a fixed component on one screen of the mobile app, which does not wrap or scroll inside a component: labels sit in tabs and buttons, due lines in the one-line strip under each task (the same strip appears alone on the lock screen), and help text in bubbles and panels whose height is fixed per screen. The usable width of each component depends on what else it carries, such as the task's icon and status badge in a strip or the button row under a bubble, so HR Systems has measured each key separately and each key has its own limit. Each `text` holds at most the number of units in this table:

| Screen and component | Key | Limit |
| --- | --- | --- |
| Navigation bar | `nav.home` | 8 |
| Navigation bar | `nav.tasks` | 8 |
| Navigation bar | `nav.documents` | 8 |
| Navigation bar | `nav.report` | 8 |
| Navigation bar | `nav.leave` | 8 |
| Navigation bar | `nav.contact` | 8 |
| Notifications (push and in-app) | `notify.welcome` | 57 |
| Notifications (push and in-app) | `notify.start_update` | 49 |
| Notifications (push and in-app) | `notify.sign_reminder` | 40 |
| Home: banner and profile line | `welcome.banner` | 39 |
| Home: banner and profile line | `profile.job` | 39 |
| My tasks: task title | `task.sign.title` | 18 |
| My tasks: task title | `task.cos.title` | 15 |
| My tasks: task title | `task.visa.title` | 9 |
| My tasks: task title | `task.flight.title` | 15 |
| My tasks: task title | `task.rtw.title` | 21 |
| My tasks: task title | `task.address.title` | 12 |
| My tasks: task title | `task.bank.title` | 11 |
| My tasks: task title | `task.gp.title` | 16 |
| My tasks: task title | `task.ni.title` | 21 |
| My tasks: task title | `task.probation.title` | 15 |
| My tasks: due line (also shown alone on the lock screen) | `task.sign.due` | 14 |
| My tasks: due line (also shown alone on the lock screen) | `task.cos.due` | 16 |
| My tasks: due line (also shown alone on the lock screen) | `task.visa.due` | 16 |
| My tasks: due line (also shown alone on the lock screen) | `task.flight.due` | 14 |
| My tasks: due line (also shown alone on the lock screen) | `task.rtw.due` | 12 |
| My tasks: due line (also shown alone on the lock screen) | `task.address.due` | 14 |
| My tasks: due line (also shown alone on the lock screen) | `task.bank.due` | 12 |
| My tasks: due line (also shown alone on the lock screen) | `task.gp.due` | 12 |
| My tasks: due line (also shown alone on the lock screen) | `task.ni.due` | 10 |
| My tasks: due line (also shown alone on the lock screen) | `task.probation.due` | 19 |
| My tasks: task help bubble | `task.visa.tooltip` | 48 |
| My tasks: task help bubble | `task.rtw.tooltip` | 37 |
| My documents: tab labels | `documents.contract.label` | 8 |
| My documents: tab labels | `documents.relocation.label` | 8 |
| My documents: tab labels | `documents.cos.label` | 8 |
| My documents: tab labels | `documents.bank.label` | 8 |
| Report a change: field labels | `report.address.label` | 8 |
| Report a change: field labels | `report.contact.label` | 8 |
| Report a change: field labels | `report.status.label` | 8 |
| Report a change: help bubble | `report.address.tooltip` | 55 |
| Report a change: help bubble | `report.status.tooltip` | 38 |
| Request leave | `leave.unpaid.label` | 8 |
| Request leave | `leave.unpaid.tooltip` | 45 |
| Request leave | `leave.unpaid.counter` | 19 |
| Request leave | `absence.warning` | 45 |
| Work and pay: help panel | `work.second.tooltip` | 57 |
| Work and pay: help panel | `work.location.tooltip` | 54 |
| Work and pay: help panel | `hours.tooltip` | 30 |
| Work and pay: help panel | `job.change.tooltip` | 40 |
| Work and pay: help panel | `abroad.work.tooltip` | 40 |
| Work and pay: help panel | `salary.tooltip` | 54 |
| Relocation: labels | `relocation.claim.label` | 8 |
| Relocation: help panel | `relocation.accommodation.tooltip` | 37 |
| Relocation: help panel | `relocation.shipping.tooltip` | 37 |
| Relocation: help panel | `relocation.allowance.tooltip` | 23 |
| Relocation: help panel | `relocation.claim.tooltip` | 41 |
| Leaving and repayment: help panel | `repay.tooltip` | 60 |
| Leaving and repayment: help panel | `repay.exception.tooltip` | 53 |
| Leaving and repayment: help panel | `leaving.tooltip` | 53 |
| Leaving and repayment: help panel | `probation.repay.tooltip` | 42 |
| Leaving and repayment: help panel | `licence.tooltip` | 44 |
| E-signature envelope | `envelope.subject` | 25 |
| E-signature envelope | `envelope.message` | 44 |
| E-signature envelope | `envelope.button.sign` | 8 |
| E-signature envelope | `envelope.button.decline` | 8 |
| E-signature envelope | `envelope.complete` | 39 |
| Contact HR | `contact.tooltip` | 49 |

## 4. Onboarding video subtitles (`.srt`)

4.1 Videos are edited and locked before subtitling. The Chinese file has exactly the same cues as the English file: the same number of cues, the same cue numbers and the same start and end times, to the millisecond.

4.2 Each cue has exactly one line of text, of at most 21 units.

4.3 Reading speed: a cue may hold at most 5 units for each second it is on screen (end time minus start time). A cue shown for 1.9 seconds holds at most 9.5 units.

4.4 No full stop at the end of a cue, and no brackets of any kind (round, square or curly, half-width or full-width) anywhere in a cue.

4.5 Each cue renders what is said in that cue. Where Chinese word order needs it, part of a sentence may move to the next or the previous cue of the same sentence, but nothing may be left out.
