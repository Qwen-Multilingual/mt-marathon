# Mandarin IVR: voice and prompt specification

Fenmoor Airways · Contact Centre Systems · Issue 4, June 2026

Our Mandarin phone line plays text-to-speech (TTS) prompts. The prompt texts live in `ivr-prompts.en.xlsx`; the Chinese goes in column E of the `Prompts` sheet and is loaded into the IVR as written.

## 1. Voice and rate

The Mandarin voice runs at the rate we set for all our lines. Measured on our live prompts, it speaks 4.5 syllables a second (270 a minute), within the 240–280 a minute of standard Mandarin broadcast speech.

## 2. How we estimate a prompt's length

We estimate the spoken length of a Chinese prompt before recording sign-off as follows:

- every Chinese character counts 1 unit;
- every digit and every Latin letter counts 1 unit (flight numbers are read out character by character);
- the symbols £ and % count 2 units each (read as 英镑 and 百分之);
- spaces and other symbols count 0;
- spoken length in seconds = units ÷ 4.5, plus 0.3 seconds for every comma (，or ,), enumeration comma (、), semicolon and colon, and 0.6 seconds for every full stop, question mark and exclamation mark, of either width.

## 3. Maximum lengths

Callers hang up during long prompts, and the platform's menu timer starts when a prompt begins. Each prompt type has a maximum spoken length:

| Type (column C) | What it is | Maximum |
|---|---|---|
| `announcement` | Messages played before the menu | 30 seconds |
| `menu` | Menu prompts listing key presses | 20 seconds |
| `info` | Information played after a key press | 40 seconds |

The limit of a type applies to every prompt of that type.

## 4. Writing for the ear

- Prompts are heard once. Keep key presses in the order the English gives them.
- Web addresses are read out as written; keep them as in the English.
- Do not use brackets or quotation marks the voice cannot read.
