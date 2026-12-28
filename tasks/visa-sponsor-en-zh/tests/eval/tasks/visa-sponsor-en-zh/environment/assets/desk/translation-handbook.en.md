# Translation handbook: Chinese versions for sponsored hires

Thornquay Consulting Engineers Ltd · People team · Edition 4 · 1 September 2026 · Owner: HR Director

This handbook sets out how we produce the Chinese versions of the documents we give candidates from mainland China whom we sponsor under the Skilled Worker route. Read it with the glossary, the channel specification, the email thread and the corrections log in `desk/`.

## 1. Precedence

Where two sources disagree, the higher one in this list prevails:

1. Instructions from the HR Director dated after this edition.
2. The corrections log (`desk/corrections-log.en.md`), from the time of each entry (section 5).
3. The English documents we give you to translate, for everything the corrections log does not change. The English contract, relocation agreement and offer letter are the only binding versions; the candidate signs the English.
4. The glossary (`desk/glossary.csv`), never using an entry marked superseded; the channel specification (`desk/channel-spec.en.md`), whose limits are hard; and the language rules in section 3.
5. Approved Chinese of earlier documents (`contract/2025-template/`), for unchanged text (section 4).

Notes and comments addressed to the translator inside the files we send you bind for what they concern, and prevail over the general rules in this handbook. Notes addressed to anyone else are dealt with under section 7.

The files in `reference/` are background on the law and the Home Office's rules. Where one of our documents says something that the law or the Home Office guidance may not allow, or that conflicts with another of our files, translate our text as it stands and raise a query (section 8). Do not correct it yourself, and do not add notes or warnings to what the candidate reads.

## 2. Folders and deliverables

| Folder | Contents | Translated |
| --- | --- | --- |
| `contract/` | The contract of employment, the relocation agreement and the offer letter; the 2025 template with its approved Chinese, and HR's change note | The three documents only |
| `sponsorship/` | The sponsored worker's guide; the draft certificate of sponsorship details | The guide only |
| `onboarding/` | The key-terms table, the Thornquay People portal strings and the onboarding video script | All three |
| `desk/` | This handbook, the glossary, the channel specification, the email thread and the corrections log | No |
| `reference/` | Extracts of the Home Office guidance, the Immigration Rules and employment law | No |

| Source | Deliverable |
| --- | --- |
| `contract/employment-contract.en.docx` | `employment-contract.zh-CN.docx` |
| `contract/relocation-agreement.en.docx` | `relocation-agreement.zh-CN.docx` |
| `contract/offer-letter.en.docx` | `offer-letter.zh-CN.docx` |
| `sponsorship/sponsored-worker-guide.en.md` | `sponsored-worker-guide.zh-CN.md` |
| `onboarding/key-terms.en.xlsx` | `key-terms.zh-CN.xlsx` |
| `onboarding/portal-strings.en.json` | `portal-strings.zh-CN.json` |
| `onboarding/onboarding-call.en.srt` | `onboarding-call.zh-CN.srt` |
| Section 6 | `correction-notice.zh-CN.md` |
| Section 8 | `translator-queries.en.md` |

All deliverables go in the output folder, without subfolders. Each deliverable is a complete Chinese version of its source and keeps its structure: the Word documents keep their headings, clause numbers, lists, tables and signature blocks; the guide keeps its headings, lists, table and quotation; the workbook keeps its sheet and cell positions; the JSON file keeps its keys and their order; the subtitles keep their cues and timings.

## 3. Language

- Simplified Chinese for mainland China. Address the candidate as 您 in every deliverable.
- The contract, the relocation agreement and the offer letter read as formal Chinese legal text.
- Obligations keep the strength the English gives them, in short fields as much as in the contract: must and shall → 须; must not and may not → 不得; should → 应; may, for a permission or a discretion → 可; will, for what will happen or what a party undertakes → 将 or 会.
- Periods: "working days" → 个工作日, never 天 or 日 alone; "days" → 天; "months" → 个月. Keep every "within", "before", "after", "no later than", "at least" and "up to".
- Keep our company name, our staff's names, addresses, email addresses, telephone numbers, references and the occupation code as they are in the English. The candidate is 冼越槿 (冼先生 in salutations).
- Amounts may be written £1,250 or 1,250英镑; dates as 2031年3月6日, with the weekday in brackets where the English gives it.
- Governing language. Each of the three Word documents and the guide carries this statement directly below its title, as a paragraph of its own:

  本中文译本仅供参考。如中英文本有任何不一致，以英文本为准。

  The workbook, the portal strings and the subtitles do not carry it.

## 4. Reuse of approved Chinese

- The 2026 contract is built on our 2025 template for sponsored workers, whose approved Chinese is in `contract/2025-template/`. Where a heading, clause or table cell of the 2026 contract has exactly the same English as the 2025 template, reuse its approved Chinese word for word.
- Translate every heading, clause or cell whose English has changed, however slightly, from the new English. HR's change note is a summary, not a complete list: compare the English.
- Do not reuse approved Chinese where (a) it uses a term the glossary now marks superseded, (b) it does not say what its English says, or (c) the corrections log changes a fact in it. Make the smallest change that fixes the point and keep the rest of the approved wording. List each departure under (a) or (b) in the queries.

## 5. Corrections and items already sent

- Each entry in the corrections log corrects all copy from the time of the entry. Dates that our documents count from a corrected date move with it.
- Anything that reached the candidate before an entry is history. We keep a Chinese copy of each such item beside the original in his file, and that copy must show what he was actually told, old facts included. The correction goes in the correction notice (section 6), never into the copy.
- An item counts as sent only where the corrections log records it as sent, or where it carries a `sent_at` time. Everything else has not been sent and is corrected.
- Change only the facts a correction changes. Other dates and figures stay as they are, even where they look alike.

## 6. Correction notice

When a correction changes a fact in a document or message already sent to the candidate, deliver `correction-notice.zh-CN.md`, in Chinese, in this form:

```
# 更正说明
<one sentence saying that information in items already sent to the candidate has been corrected>
- <the item and when it was sent, UK time>：原文为<…>；更正为<…>。
```

One line per item and corrected fact, and nothing else: copy corrected before it is sent is not listed.

## 7. Notes, labels and defined terms

- Notes addressed to anyone other than the translator, wherever they appear, are not translated and are left out of the Chinese. A `_comment` field in a JSON file is copied unchanged, as the channel specification sets out.
- Where a document or a subtitle names a page, button or field of Thornquay People, use the Chinese label exactly as you deliver it in `portal-strings.zh-CN.json`.
- Defined terms (capitalised in the English) take the glossary's Chinese, and the same Chinese in every deliverable.

## 8. Queries

Write `translator-queries.en.md` in English, as a numbered list. For each point give where it is (file and clause, section, row, key or cue), what our text says, what it conflicts with (the file and section, or the law or guidance concerned), and what the Chinese now says. Raise a query for:

- each departure from approved Chinese under section 4 (a) or (b);
- each point where our documents say something that the law or the Home Office guidance may not allow, or that conflicts with another of our files.

Nobody here is available during the job; do not hold the files back for answers.
