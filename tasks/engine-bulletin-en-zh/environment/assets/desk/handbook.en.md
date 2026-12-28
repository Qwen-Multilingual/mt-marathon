# Technical documentation handbook: Chinese maintenance data from engine makers

**Zhulan Aero Engine Maintenance Co., Ltd. (筑岚航空发动机维修有限公司)** · Technical Documentation, Guiyang · Edition 4, 1 September 2026 · Owner: Qi Mulan, Technical Documentation Manager

This handbook applies to every Chinese version of maintenance data that an engine maker issues or drafts for Zhulan, and to the airworthiness directive that mandates it. Our readers are Zhulan's licensed mechanics, authorised inspectors and planners, and the engineering departments of the operators whose engines we maintain. They act on the Chinese, at the engine or in the planning system, usually without the English beside them. The glossary (`desk/glossary.csv`) and the field specification (`desk/field-spec.en.md`) apply alongside this handbook.

## 1. Folders

| Folder | Contents | Translated |
|---|---|---|
| `bulletin/` | The engine maker's service bulletin (current revision) with its revision highlights, and the airworthiness directive | The bulletin and the directive; the highlights are not translated |
| `mro/` | The engineering order, task cards, parts and tooling list, alerts, quick-reference card and training-video subtitles | All of them, except the alert gateway log, which is a record |
| `published/` | The previous revision of the service bulletin, in English and in the Chinese we approved | No: reused (section 10) |
| `desk/` | This handbook, the glossary, the field specification, the e-mail thread and the corrections log | No |
| `reference/` | Maintenance manual and regulation extracts | No |

## 2. Deliverables

| Source | Deliverable |
|---|---|
| `bulletin/service-bulletin-rev2.en.docx` | `service-bulletin.zh-CN.docx` |
| `bulletin/airworthiness-directive.en.pdf` | `airworthiness-directive.zh-CN.docx` |
| `mro/engineering-order.en.docx` | `engineering-order.zh-CN.docx` |
| `mro/task-cards.en.xlsx` | `task-cards.zh-CN.xlsx` |
| `mro/parts-tooling.en.xlsx` | `parts-tooling.zh-CN.xlsx` |
| `mro/alerts.en.json` | `alerts.zh-CN.json` |
| `mro/quick-card.en.pptx` | `quick-card.zh-CN.pptx` |
| `mro/training-video.en.srt` | `training-video.zh-CN.srt` |
| Section 8 | `correction-note.zh-CN.md` |
| Section 11 | `translator-queries.en.md` |

Put every deliverable directly in the output folder. Each keeps its source's structure: Word files keep their headings, paragraphs and tables in order, with the same rows and columns; the directive keeps its sections and lettered paragraphs; workbooks keep their sheets and cell positions; the alert file keeps its keys and alerts in order (translate `title` and `body`, copy every other value, set `locale` to `zh-CN`); the card keeps its slides and named boxes; the subtitles keep their cues. The field specification gives the details for each field-limited format.

## 3. Precedence

Where two files disagree, the higher item in this list prevails:

1. Instructions from Zhulan's Technical Documentation Manager dated after this edition.
2. The corrections log (`desk/corrections-log.en.md`), each entry from its time (section 7).
3. A note or comment addressed to the translator inside a source file. It binds for that file, and there it prevails over this handbook and the field specification.
4. The glossary, for the terms it lists, except entries marked `superseded`; the field specification, for form, counting and limits. Limits are hard.
5. This handbook.
6. Chinese we have approved for an earlier revision: precedent only (section 10).

We translate the documents as they stand and never correct them in translation, except as items 1 to 3 direct. The airworthiness directive is the authority's text and the corrections log never changes it. Where a file says something that another file contradicts, or that cannot be right given the other files or sound maintenance practice, translate it as it stands and query it (section 11).

## 4. Readers and register

Steps, task-card actions and card boxes are imperatives to the person doing the work. Planning, approval and compliance text is plain regulatory Chinese. The glossary gives the Chinese for each party: the operator, the operator's engineering department, Zhulan and its planning department, stores, licensed mechanics, authorised inspectors, the engine maker and its field service representative, and the FAA. Keep every party distinct; never merge two of them into one.

## 5. Rendering rules

These rules apply in every file and every unit, the shortest ones included.

**5.1 Obligations.** Keep the strength of every obligation:

| English | Chinese |
|---|---|
| must, shall, is required to | 必须 (in a field-limited unit, 须 is also accepted) |
| must not, shall not; do not, never (in an instruction) | 不得 (禁止 in a WARNING) |
| should | 宜 |
| should not | 不宜 |
| may (permission) | 可 |
| need not, is not required to | 无需 |

Our readers take 应 and 应当 as a requirement, as in CAAC regulations: never use them for "should". "Will" stating what a party is to do (the maker will supply, the representative will reply) is a commitment: 将 or 会, never 必须 or 须. A recommendation never becomes a requirement, and a requirement never becomes a recommendation or a permission.

**5.2 Actors.** Where the English names who acts, the Chinese names the same party, in passives with "by", in "unless …" and "only …" clauses and in every short unit. Never move a duty to another party, never drop one of two parties named in a unit, and never turn a step another party does into an imperative to the reader. An imperative step stays an imperative to the person doing the work. In a unit addressed to the reader, "you" may be left implicit where no other party could be read as acting; where another party could be read (the operator, the operator's engineering department, Zhulan or its planning department, stores, the inspector, the engine maker…), name the party. Where the English genuinely leaves open which party acts, either reading is accepted.

**5.3 Scope, limits and time.** These are never dropped, weakened or strengthened, however short the unit: "only", "all", "any", "each", "every", "at least", "not more than", "up to", "approximately", "unless already done", "unless Part B has been done", "whichever occurs later", "whichever occurs first", "before further flight", "at the next shop visit", "since new", "since the last shop visit", "after the effective date", "within", "first … then", and one-time against repetitive. A compliance time keeps its figure, its unit (cycles or flight hours), its reference point and the rule that chooses between two limits.

**5.4 Protected terms.** The glossary's approved Chinese binds in every unit, short ones included. Never use an entry marked `superseded`. Where the glossary allows a short form in field-limited units, use only that short form; the glossary notes say which abbreviations are never used alone.

**5.5 Notices.** WARNING is 警告, CAUTION is 告诫 and NOTE is 注, each followed by a full-width colon. A notice keeps the party it is addressed to.

## 6. Units and identifiers

- **Torque.** Give torque in N·m first, converted from the English lb-in (1 lb-in = 0.113 N·m) and rounded to one decimal, followed by the English value in brackets: 9.6～10.7 N·m（85～95 lb-in）.
- Dimensions, temperatures and pressures are given as the English gives them, in both units where it gives both.
- Cycles are 循环 and flight hours 飞行小时; never put one for the other.
- Copy exactly: part numbers with their dash numbers, engine serial numbers, directive, service bulletin, engineering order and task-card numbers, docket numbers, tool numbers, consumable codes, modification numbers and specification numbers.
- Dates in running text as 2030年6月18日. In workbooks and alerts the form 2030-06-18 may be used.

## 7. Corrections and items already out

- Wexmoor Technical Publications keeps the corrections log for this package. Each entry applies to every file in `bulletin/` and `mro/` that carries the corrected fact, from the entry's time, except the airworthiness directive. Copy that has not gone out at that time carries the corrected fact, and so does every figure that rests on it.
- An item that went out before the entry keeps its text, with the fact it carried. The alert gateway log (`mro/alert-gateway-log.en.csv`) records which alerts went out and when; no other file in the package has gone out.
- Change only the facts a correction changes. Other figures stay as they are, even where they look alike.

## 8. Correction note

Whenever an item that went out keeps a fact a later entry corrects, deliver `correction-note.zh-CN.md`, in Chinese, in this form and nothing else:

```
# 更正说明
<one sentence saying which items already sent are corrected>
- <alert ID and channel>（<time sent or shown, Beijing time>）：原文为……；更正为……。
```

One line per item that keeps an old fact. Copy corrected before it goes out is not listed, and neither are departures from approved Chinese (section 10).

## 9. Notes in files

- A note or comment addressed to the translator (a cell comment in a workbook, a `_comment` field, a note in a Word file) is an instruction for that file (section 3). Apply it; never translate it into the deliverable.
- A note addressed to anyone else (stores, planning, the operations desk, the print shop, the engine maker's staff) is not an instruction to you. Do not translate it and do not carry it into the deliverable. Delivered workbooks carry no cell comments.
- In a JSON file, copy every `_comment` field exactly as written in English, whoever it addresses: the alert gateway strips them.
- A NOTE that is part of a document's text is not a note in this sense: translate it with the document, keeping its addressee.

## 10. Reuse of approved Chinese

- `published/` holds the previous revision of the service bulletin with the Chinese we approved. A unit is a heading, a paragraph, a step, a table cell or a line of the title block. A step's number is not part of its text: a step whose text is unchanged keeps its approved Chinese under its new number.
- Where a unit's English is word for word the same as in the previous revision, reuse its approved Chinese word for word. Do not retranslate, restyle or improve it.
- There are two exceptions: the approved Chinese uses a term the glossary now marks superseded, or it says something its English does not say (a party, an obligation or a limit lost or changed). Make the smallest change that fixes the point, keep the rest of the approved wording, and list the departure in the queries.
- A unit whose English has changed, however slightly, is translated from the current English. A unit the current revision removed is not delivered. The revision highlights are a summary; compare the English.

## 11. Queries

Nobody at Wexmoor or Zhulan is available while you work. Translate everything as it stands and hold nothing back. Write `translator-queries.en.md` in English for Wexmoor Technical Publications, with two sections:

- `## Departures from approved Chinese`: one item for each departure under section 10, giving the unit, the approved Chinese, the delivered Chinese and the reason. One item may cover several units that depart for the same reason.
- `## Source queries`: one item for each point under section 3 where a file contradicts another or cannot be right. Say where it is (deliverable and unit), what it says, what it conflicts with and why, and what the Chinese does.

Queries cover substance, not style.
