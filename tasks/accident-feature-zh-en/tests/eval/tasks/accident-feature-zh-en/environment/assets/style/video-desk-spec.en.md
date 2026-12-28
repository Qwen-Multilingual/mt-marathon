# Video desk specification: English subtitles

Langang Evening News, English Edition — video desk. Applies to the English subtitles burned into the clips we embed in English Edition pieces (`*.en.srt`), translated from the video desk's Chinese subtitle files (`*.zh-CN.srt`).

**Note.** Our clips play in the article player at phone width with the sound off by default, so most viewers read the subtitles rather than hear the speaker. Each clip opens with a strap giving the event and its date, and the video desk adds each speaker's name and post on screen.

## 1. Cues

- Keep every cue's number, start and end. Do not merge, split, add, drop or retime cues; the cut is locked.
- Where one spoken sentence runs over several cues, its words may move between those cues, provided every fact, figure, status, source, condition and actor stays within that sentence's cues.
- No speaker labels, and no bracketed notes such as [applause] or (inaudible).

## 2. Limits

- At most 2 lines per cue and 42 characters per line: the player's subtitle area at the narrowest phone we support.
- Reading speed at most 17 characters per second: all characters of the cue's lines, divided by its duration (end minus start, in seconds).
- Counting rule: every character counts one, as Python counts it (`len()`), letters, digits, spaces and punctuation included; the line break between a cue's two lines does not count.

## 3. Whose words

- Subtitles render what each speaker said, as said, on the day: their figures, times, counts, statuses and attributions. The style sheet's update rule (section 5) does not apply to subtitles. A later or official figure is never put in a speaker's mouth, and nothing of ours is added: no explanations, glosses, attributions or later developments.
- Questions from reporters are subtitled like everything else.
- The names sheet, the withheld-name rule and the style sheet's legal-status table apply. Where a speaker uses a body's full name, use the sheet's full form; where a short form, the sheet's short form. Titles before a name come after it in English ("Lin Qiao, deputy director of ..."), with no Mr or Ms.
- Numbers: figures for every count and time (24-hour clock, no Beijing time note); dates as 5 June.
