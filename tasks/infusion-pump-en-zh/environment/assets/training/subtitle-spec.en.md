# Chinese subtitles for training videos: specification

Ormaris Medical, Clinical Education. Applies to `in-service-video.en.srt` (voice-over of the in-service video for OM-FSN-2026-07, recorded 23 October 2026).

## 1 File

Deliver one UTF-8 SRT file with the same cues as the English: the same number of cues, the same cue numbers and the same start and end times. Do not add, remove, merge or split cues.

## 2 Limits

Our limits follow the common Simplified Chinese timed-text conventions of the major streaming platforms.

- At most 2 lines per cue.
- At most 16 character units per line.
- Reading speed at most 9 character units per second of the cue's duration (end time minus start time), counting all lines of the cue.

A Han character, full-width punctuation mark or full-width letter or digit counts 1 unit; any other character (Latin letters, digits, spaces, half-width punctuation) counts 0.5 unit. Line breaks do not count.

## 3 Content

- Subtitle what the speaker means, in plain spoken Mandarin. Leave out fillers, false starts and repetitions that add nothing. Where the speaker corrects herself, subtitle only the corrected statement.
- A sentence may run on into the next cue, and its words may move between adjacent cues, as long as each cue stays within its limits.
- Name alarms, keys and screens exactly as the Chinese pump display shows them, that is, as in the delivered alarm list and help strings.
- Full-width punctuation; no full stop at the end of a cue.
