# Settlement website and claim portal: string specification for Chinese

Ridgeby Claims Administration · Portal team · Version 2.3, October 2026
Applies to `portal-strings.zh-CN.json`, which the portal loads for the Chinese pages (/zh) of www.fenwardesettlement.example.

## 1. How the portal shows strings

1.1 Each string has a fixed slot sized when the English layout was set: navigation tabs, buttons, field labels, help lines under fields, banners and error boxes. On the phone layout the portal cuts any string over its limit at the limit, without warning, so whatever comes last in a string is what the Class Member loses.

1.2 Counting rule. Every character counts as one: Chinese characters, Latin letters, digits, punctuation marks (full-width or half-width), symbols and spaces. A placeholder counts as written, braces included, so `{confirmation_no}` counts as 17. Line breaks are not allowed.

1.3 Example: `请在{deadline}前上传文件。` counts 18: 请在 (2), `{deadline}` (10), 前上传文件 (5) and 。 (1).

## 2. File structure

2.1 The same JSON structure as the English file: the same keys in the same order, `site` copied, `locale` set to `zh-CN`. `_comment` is not delivered.

2.2 Placeholders are filled in by the portal. It recognises only `{confirmation_no}`. Keep each placeholder exactly as in the English, once; do not fill it in and do not add others.

2.3 Labels that other pages or documents quote (tabs, buttons, links and option labels) must not end with punctuation.

## 3. Limits

In characters under 1.2:

| Key | Limit (characters) |
|---|---|
| `nav.home` | 3 |
| `nav.faq` | 5 |
| `nav.file_claim` | 7 |
| `nav.documents` | 5 |
| `nav.contact` | 5 |
| `banner.deadline` | 60 |
| `banner.hearing` | 54 |
| `claim.start.title` | 5 |
| `claim.start.body` | 61 |
| `claim.uid.label` | 6 |
| `claim.uid.help` | 25 |
| `claim.pin.label` | 5 |
| `claim.no_uid.link` | 9 |
| `claim.option.title` | 9 |
| `claim.option_a.label` | 18 |
| `claim.option_a.help` | 58 |
| `claim.option_b.label` | 11 |
| `claim.option_b.help` | 46 |
| `claim.identity.note` | 40 |
| `claim.losses.upload` | 24 |
| `claim.losses.help` | 37 |
| `claim.time.hours` | 16 |
| `claim.time.attest` | 55 |
| `claim.rep.toggle` | 21 |
| `claim.rep.help` | 48 |
| `claim.payment.title` | 12 |
| `claim.payment.electronic` | 25 |
| `claim.payment.check` | 15 |
| `claim.review.title` | 9 |
| `claim.attest` | 50 |
| `button.next` | 4 |
| `button.back` | 3 |
| `button.save` | 8 |
| `button.submit` | 5 |
| `claim.done.title` | 8 |
| `claim.done.body` | 65 |
| `error.uid.format` | 24 |
| `error.uid.not_found` | 56 |
| `error.pin` | 36 |
| `error.option.none` | 34 |
| `error.option.both` | 21 |
| `error.hours.range` | 17 |
| `error.docs.missing` | 27 |
| `error.deadline.passed` | 50 |
| `error.excluded` | 51 |
| `info.exclusion` | 54 |
| `info.objection` | 58 |
| `footer.admin` | 66 |
