# BH-EC control panel: text import specification for language packs

**Brannholm Marine AS · Technical Documentation**
Document BH-EC-TS-07, Revision C, 21 October 2026. Applies to control software 4.2 and later.

Software 4.2 can display its texts in English or in Chinese (SETTINGS > LANGUAGE). A language pack consists of two files, which the service engineer loads into the panel:

- the alarm and event list (XLSX), and
- the panel texts (JSON).

The panel is a 10.4-inch touch screen (800 × 600 pixels). It does not scroll or shrink text: text that does not fit its field is cut off.

## 1. How Chinese text is measured

The Chinese pack uses a larger font than the English pack. Measure Chinese text in units:

- a Chinese character, and any full-width character or punctuation mark (，。、：；（）「」【】 and so on), counts 1 unit;
- every other character counts ½ unit: Latin letters, digits, half-width punctuation, spaces and symbols such as ° ³ µ / - %.

Example: `泵X-9流量低于2 m³/h` counts 1 (泵) + 1.5 (X-9) + 4 (流量低于) + 0.5 (2) + 0.5 (space) + 2 (m³/h) = 9.5 units. (X-9 is not a BH-EC tag.)

## 2. Alarm and event list (`alarm-list`, XLSX)

Keep the sheet name `Alarms`, the header in row 1 and one row per code from row 2, in the order of the English list. Keep the five columns in their order. Do not add, remove or reorder rows.

| Column | Content | Shown | Chinese limit |
|---|---|---|---|
| A Code | Alarm or event code | panel | copy unchanged |
| B Class | STOP, WARN or EVENT | panel (symbol) | copy unchanged |
| C Message | One-line text in the alarm banner and the alarm summary | panel | 18 units |
| D Cause | What triggers the alarm | printed alarm list only | none |
| E Action | Help text: the panel opens it when the operator presses the alarm line; four lines, wrapped automatically | panel | 88 units |

The header row may be translated.

## 3. Panel texts (`hmi-texts`, JSON)

Keep the file's structure: the same top-level fields and the same keys in `texts`, in the same order. Set `language` to `zh-CN`. The key prefix gives the field and its limit:

| Prefix | Field | Chinese limit |
|---|---|---|
| `mode.` | Operating mode, shown on the mode selector and in the status bar | 6 units |
| `btn.` | Button | 6 units |
| `menu.` | Menu item | 8 units |
| `status.` | Status bar message | 20 units |
| `dlg.` | Confirmation dialog: three lines, wrapped automatically | 66 units |

- Placeholders in braces, such as `{seal}` or `{hours}`, are replaced by the panel with a value. Keep each placeholder exactly as written; count it as written.
- Where a text names a mode, a button or a menu item, use that item's Chinese text from the same file.
- Equipment tags (BV-07, TRO-02 and so on) and alarm codes stay as written.

## 4. Before loading

The service engineer loads a language pack only if every text is within its limit. A pack that fails the check is returned to the translator.
