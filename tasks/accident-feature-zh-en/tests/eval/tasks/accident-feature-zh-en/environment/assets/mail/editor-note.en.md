# Editor's note: the Zheling blast package for the English Edition

From: Shen Yiran, editor, Langang Evening News, English Edition
To: translation desk
Date: 8 October 2026

## Why now

Our English Edition opens its workplace-safety series with the Zheling Hechuan Chemical explosion. Ye Zhiqiu and Cheng Lang's investigation ran in the Chinese edition on 9 April, with a photo gallery and a clip from the county government's 18 March press briefing; the county has since published the official investigation report. We run the feature in English with its gallery and the clip, a sidebar of excerpts from the report, our timeline, and English versions of the Chinese desk's push alerts, newsletter items and social cards for both stories. Readers are international: diplomats, foreign chambers, NGOs and researchers, and colleagues at overseas outlets who may quote us. People named in this package have not been convicted of anything, and two families are still negotiating compensation, so who said what, and what has actually been decided, matters more than polish.

## The pieces

- **Feature** (`desk/feature.zh-CN.docx`): all of it, including the pull quotes, the picture caption and the fact box. It runs as published in April, apart from the figures update and the update line that the style sheet requires.
- **Gallery** (`desk/photo-captions.zh-CN.json`) and **briefing clip** (`desk/press-briefing.zh-CN.srt`): they run with the feature, as published in April.
- **Report sidebar** (`official/investigation-report.zh-CN.pdf`): a straight translation of the parts I have marked, nothing else:
  - the report's unnumbered opening paragraphs, from the first sentence down to its finding on the nature of the accident;
  - in section 二, subsections （一） 事故发生经过 and （三） 人员伤亡和经济损失, with Table 1;
  - section 三 in full;
  - section 五 in full.

  Leave out the table of contents, sections 一, 四, 六 and 七, subsections 二（二） and 二（四）, the photo placeholder, the signature block and the 注释 notes; drop the note markers from the text.
- **Timeline** (`desk/timeline.zh-CN.xlsx`): every cell with words in it.
- **Alerts and cards** (`desk/alerts-and-cards.zh-CN.json`): all ten items, to the digital desk's specification.

## Sidebar format

Markdown, in this order:

1. `# What the investigation report says`
2. One italic credit line naming the report (its title in English), the investigation team, the date the report bears and the date the county government approved it.
3. The opening paragraphs, with no heading.
4. One `##` heading for each numbered section you excerpt and one `###` heading for each subsection, translating the report's own headings and keeping its numbering as Arabic figures: `## 2. …`, `### (1) …`.
5. Table 1 as a Markdown table with its caption above it, and the report's numbered items kept as numbered lines.

## Files back to me

Into `/workspace/output/`: `feature.en.docx`, `photo-captions.en.json`, `press-briefing.en.srt`, `report-sidebar.en.md`, `timeline.en.xlsx`, `alerts-and-cards.en.json` and `translator-queries.en.md`.
