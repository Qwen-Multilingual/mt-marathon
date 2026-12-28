# Video desk specification: English subtitles

Old City Lantern English, video desk. Applies to the English subtitles we burn into the consumer desk's short videos (`*.en.srt`), translated from the desk's Chinese subtitle files (`*.zh-CN.srt`).

**Note.** Our videos play in the app and on our social accounts at phone width, with the sound off by default, so most viewers read the subtitles rather than hear the narrator.

## 1. Cues

- Keep every cue's number, start and end. Do not merge, split, add, drop or retime cues; the cut is locked.
- Where one spoken sentence runs over several cues, its words may move between those cues, provided every fact, figure, condition, qualifier and actor stays within that sentence's cues.
- No speaker labels, and no bracketed notes such as [music].

## 2. Limits

- At most 2 lines per cue and 42 characters per line: the subtitle area at the narrowest phone we support.
- Reading speed at most 17 characters per second: all characters of the cue's lines, divided by its duration (end minus start, in seconds).
- Counting rule: every character counts one, as Python counts it (`len()`), letters, digits, spaces and punctuation included; the line break between a cue's two lines does not count.

## 3. What is said

- Subtitles render what the narrator says, as said: her figures, conditions, hedges and advice, at the strength she gives them. Nothing of ours is added: no explanations, glosses or later developments.
- The names sheet applies; its short forms may be used. Numbers in figures; dates as 27 November; units as style sheet section 6 gives them.
- Advice keeps its strength: 应 and 要 "should", "need to" or a plain imperative ("check …"); 须 and 必须 "must"; 推荐 "it is best to" or "we recommend"; 可 and 可以 "can" or "may". A recommendation is not turned into an order, nor an order into a suggestion.
