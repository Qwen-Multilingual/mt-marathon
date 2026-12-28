"""Deterministic checks and MQM unit alignment for console-release-en-zh.

Every width uses the counting rule of l10n/ui-width-spec.en.md section 1, implemented once in columns(); build.py
enforces the same limits on the golden package and the alternatives. Which strings and guide blocks are unchanged,
changed, new or removed is computed from the 4.1 and 4.2 English inputs at run time. Full-width punctuation, symbols
and spaces in regex literals are written as escapes; CJK ideographs are written as they are.
"""
import json
import re

from tools.mtm import formats

CHAPTERS = ("retention-and-legal-hold", "deletion-and-sanitisation", "restore-and-recovery", "roles-and-permissions",
            "vaults-and-encryption")
OLD_CHAPTERS = ("retention-and-legal-hold", "restore-and-recovery", "roles-and-permissions", "vaults-and-encryption")
STRINGS, NOTES, NOTIFICATIONS, DECK, QUERIES = ("ui-strings.zh-CN.json", "release-notes.zh-CN.md",
                                                "notifications.zh-CN.json", "support-training.zh-CN.pptx",
                                                "translator-queries.en.md")
SRC_STRINGS, OLD_STRINGS_EN, OLD_STRINGS_ZH = ("release/4.2/ui-strings.en.json", "release/4.1/ui-strings.en.json",
                                               "release/4.1/ui-strings.zh-CN.json")
SRC_NOTES, SRC_NOTIFICATIONS, SRC_DECK = ("release/4.2/release-notes.en.md", "release/4.2/notifications.en.json",
                                          "release/4.2/support-training.en.pptx")


def chapter_out(chapter):
    return chapter + ".zh-CN.md"


def chapter_src(chapter):
    return f"release/4.2/admin-guide/{chapter}.en.md"


def chapter_old(chapter, language):
    return f"release/4.1/admin-guide/{chapter}.{language}.md"


# ------------------------------------------------------------------------------------------- width rule (spec 1)
PLURAL_KEYWORDS = ("zero", "one", "two", "few", "many", "other")
PLACEHOLDER_COLUMNS, POUND_COLUMNS = 10, 4
NARROW = "\u00a0\u2002\u2009\u200a\u202f"
ZERO_WIDTH = "\u200b\ufeff"
COMPONENT_LIMITS = {"button": 12, "menu": 16, "tab": 12, "badge": 10, "status": 20, "label": 40, "title": 28,
                    "empty": 24, "hint": 32, "toast": 56, "tooltip": 80, "banner": 96, "error": 72,
                    "row": None, "body": None, "help": None}
NOTIFICATION_LIMITS = {("email", "subject"): 40, ("email", "preheader"): 64, ("push", "title"): 20,
                       ("push", "body"): 72, ("banner", "text"): 88}
DECK_LIMITS = {"Title": 34, "Callout": 52}


class ICUError(ValueError):
    pass


def char_columns(ch):
    if ch in ZERO_WIDTH:
        return 0
    if "\x20" <= ch <= "\x7e" or ch in NARROW:
        return 1
    return 2


def text_columns(text):
    return sum(char_columns(ch) for ch in text)


def parse_icu(text):
    nodes, pos = _message(text, 0, False, None)
    if pos != len(text):
        raise ICUError(f"unexpected {text[pos]!r} at {pos}")
    return nodes


def _message(text, pos, in_plural, closing_tag):
    nodes, buf = [], []

    def flush():
        if buf:
            nodes.append(("text", "".join(buf)))
            buf.clear()

    while pos < len(text):
        ch = text[pos]
        if ch == "'":
            nxt = text[pos + 1] if pos + 1 < len(text) else ""
            if nxt == "'":
                buf.append("'")
                pos += 2
                continue
            if nxt and nxt in "{}#<>|":
                end = text.find("'", pos + 1)
                if end < 0:
                    raise ICUError("unterminated quoted literal")
                buf.append(text[pos + 1:end])
                pos = end + 1
                continue
            buf.append(ch)
            pos += 1
            continue
        if ch == "{":
            flush()
            node, pos = _argument(text, pos + 1)
            nodes.append(node)
            continue
        if ch == "}":
            break
        if ch == "#" and in_plural:
            flush()
            nodes.append(("pound",))
            pos += 1
            continue
        if ch == "<":
            end = text.find(">", pos)
            if end < 0:
                raise ICUError("unterminated tag")
            inner = text[pos + 1:end]
            if inner.startswith("/"):
                if closing_tag != inner[1:]:
                    raise ICUError(f"unexpected closing tag </{inner[1:]}>")
                flush()
                return nodes, pos
            if not inner or not all(c.isalnum() or c in "_-" for c in inner):
                raise ICUError(f"bad tag <{inner}>")
            flush()
            children, pos = _message(text, end + 1, in_plural, inner)
            close = "</" + inner + ">"
            if not text.startswith(close, pos):
                raise ICUError(f"unclosed tag <{inner}>")
            nodes.append(("tag", inner, children))
            pos += len(close)
            continue
        buf.append(ch)
        pos += 1
    flush()
    if closing_tag is not None:
        raise ICUError(f"unclosed tag <{closing_tag}>")
    return nodes, pos


def _skip(text, pos):
    while pos < len(text) and text[pos].isspace():
        pos += 1
    return pos


def _ident(text, pos):
    pos = _skip(text, pos)
    start = pos
    while pos < len(text) and (text[pos].isascii() and (text[pos].isalnum() or text[pos] == "_")):
        pos += 1
    if start == pos:
        raise ICUError(f"expected an argument name at {pos}")
    return text[start:pos], _skip(text, pos)


def _argument(text, pos):
    name, pos = _ident(text, pos)
    if pos < len(text) and text[pos] == "}":
        return ("arg", name), pos + 1
    if pos >= len(text) or text[pos] != ",":
        raise ICUError(f"bad argument {name!r}")
    kind, pos = _ident(text, pos + 1)
    if kind in ("number", "date", "time"):
        end = text.find("}", pos)
        if end < 0:
            raise ICUError("unterminated argument")
        return ("arg", name), end + 1
    if kind not in ("plural", "select", "selectordinal"):
        raise ICUError(f"unknown argument type {kind!r}")
    if pos >= len(text) or text[pos] != ",":
        raise ICUError(f"{kind} without options")
    pos = _skip(text, pos + 1)
    if kind != "select" and text.startswith("offset:", pos):
        pos += len("offset:")
        while pos < len(text) and text[pos].isdigit():
            pos += 1
        pos = _skip(text, pos)
    options = {}
    while pos < len(text) and text[pos] != "}":
        start = pos
        while pos < len(text) and not text[pos].isspace() and text[pos] != "{":
            pos += 1
        selector = text[start:pos]
        if not selector:
            raise ICUError("empty selector")
        if kind == "select" and not all(c.isascii() and (c.isalnum() or c in "_-") for c in selector):
            raise ICUError(f"bad select key {selector!r}")
        if kind != "select" and not (selector in PLURAL_KEYWORDS or (selector[0] == "=" and selector[1:].isdigit())):
            raise ICUError(f"bad plural selector {selector!r}")
        if selector in options:
            raise ICUError(f"duplicate selector {selector!r}")
        pos = _skip(text, pos)
        if pos >= len(text) or text[pos] != "{":
            raise ICUError(f"selector {selector!r} without a message")
        branch, pos = _message(text, pos + 1, kind != "select", None)
        if pos >= len(text) or text[pos] != "}":
            raise ICUError(f"unterminated branch {selector!r}")
        options[selector] = branch
        pos = _skip(text, pos + 1)
    if pos >= len(text):
        raise ICUError(f"unterminated {kind}")
    if "other" not in options:
        raise ICUError(f"{kind} {name!r} has no 'other' branch")
    return (kind, name, options), pos + 1


def _widths(nodes):
    widths = {0}
    for node in nodes:
        if node[0] == "text":
            options = {text_columns(node[1])}
        elif node[0] == "arg":
            options = {PLACEHOLDER_COLUMNS}
        elif node[0] == "pound":
            options = {POUND_COLUMNS}
        elif node[0] == "tag":
            options = _widths(node[2])
        else:
            options = {w for branch in node[2].values() for w in _widths(branch)}
        widths = {a + b for a in widths for b in options}
    return widths


def columns(message):
    """Display columns of a message: the widest combination of its plural and select branches (spec 1)."""
    return max(_widths(parse_icu(message)))


def icu_shape(nodes, shape=None):
    """{'args': {name: kind}, 'tags': {name: count}, 'options': {name: set of selectors}} of a parsed message."""
    shape = {"args": {}, "tags": {}, "options": {}} if shape is None else shape
    for node in nodes:
        if node[0] == "arg":
            shape["args"].setdefault(node[1], "arg")
        elif node[0] == "tag":
            shape["tags"][node[1]] = shape["tags"].get(node[1], 0) + 1
            icu_shape(node[2], shape)
        elif node[0] in ("plural", "select", "selectordinal"):
            shape["args"][node[1]] = node[0]
            shape["options"].setdefault(node[1], set()).update(node[2])
            for branch in node[2].values():
                icu_shape(branch, shape)
    return shape


def string_limit(key, metadata):
    meta = metadata.get("@" + key) if isinstance(metadata, dict) else None
    if isinstance(meta, dict) and isinstance(meta.get("maxWidth"), int):
        return meta["maxWidth"]
    parts = key.split(".")
    return COMPONENT_LIMITS.get(parts[1]) if len(parts) > 2 else None


def strings_over(zh, en):
    """Problems with the width of a zh-CN strings object against the 4.2 English metadata."""
    problems = []
    for key, value in zh.items():
        if key.startswith("@") or not isinstance(value, str) or key not in en:
            continue
        limit = string_limit(key, en)
        if limit is None:
            continue
        try:
            size = columns(value)
        except ICUError:
            continue
        if size > limit:
            problems.append(f"{key} {size} columns (limit {limit})")
    return problems


def notifications_over(data):
    problems = []
    for template in data.get("templates", []) if isinstance(data, dict) else []:
        if not isinstance(template, dict):
            continue
        for (channel, field), limit in NOTIFICATION_LIMITS.items():
            value = template.get(field)
            if template.get("channel") == channel and isinstance(value, str):
                try:
                    size = columns(value)
                except ICUError:
                    size = text_columns(value)
                if size > limit:
                    problems.append(f"{template.get('id')} {field} {size} columns (limit {limit})")
    return problems


def deck_over_spec(spec):
    """Width problems of a deck given as its source of record (build time)."""
    problems = []
    for number, slide in enumerate(spec["slides"], 1):
        for name, field in (("Title", "title"), ("Callout", "callout")):
            if field in slide and text_columns(slide[field]) > DECK_LIMITS[name]:
                problems.append(f"slide {number} {name} {text_columns(slide[field])} columns (limit {DECK_LIMITS[name]})")
    return problems


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0f",
                      "0123456789:.%/")
SPACE = "[\\s\u00a0\u2002\u2003\u2009\u200a\u202f\u3000\u200b]"
SPACES = re.compile(SPACE + "+")
TERM_NEW, TERM_OLD = "保留期锁定", "保留锁"


def _norm(text):
    return text.translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
def _json_input(ctx, name):
    return json.loads(ctx.input(name).read_text(encoding="utf-8"))


def _json_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        return None, name + " is not UTF-8 JSON: " + type(exc).__name__
    if not isinstance(data, dict):
        return None, name + " is not a JSON object"
    return data, ""


def _md_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except UnicodeError:
        return None, name + " is not UTF-8 text"


def _md_input(ctx, name):
    return ctx.input(name).read_text(encoding="utf-8")


def _blocks(text):
    return formats.md_blocks(text)


def _deck_output(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, DECK + " is missing"
    try:
        return formats.pptx_slides(path), ""
    except Exception as exc:
        return None, DECK + " cannot be read as PPTX: " + type(exc).__name__


def _deck_input(ctx):
    return formats.pptx_slides(ctx.input(SRC_DECK))


def _shape(slide, name, index):
    """The text of a slide's shape by name; by its position among text shapes when no shape has that name."""
    for shape in slide["shapes"]:
        if shape["name"] == name:
            return shape["text"]
    if not any(shape["name"] in ("Title", "Body", "Callout") for shape in slide["shapes"]):
        texts = [shape["text"] for shape in slide["shapes"]]
        return texts[index] if index < len(texts) else None
    return None


def _strings_input(ctx):
    return _json_input(ctx, SRC_STRINGS)


def _text_keys(data):
    return [key for key, value in data.items() if not key.startswith("@")]


def _string_status(ctx):
    """{key: 'unchanged'|'changed'|'new'} for 4.2 keys and the list of keys 4.2 removed."""
    new, old = _strings_input(ctx), _json_input(ctx, OLD_STRINGS_EN)
    status = {}
    for key in _text_keys(new):
        status[key] = "new" if key not in old else ("unchanged" if old[key] == new[key] else "changed")
    removed = [key for key in _text_keys(old) if key not in new]
    return status, removed


# ------------------------------------------------------------------------------------------- figure patterns
NOT_DIGIT_BEFORE = "(?<![\\d.])"
NOT_DIGIT_AFTER = "(?![\\d]|\\.\\d)"
CN_NUM = {7: "七", 14: "十四", 2: "两|二", 15: "十五", 30: "三十", 24: "二十四", 72: "七十二", 12: "十二", 20: "二十"}
DAYS = "天|日(?!\\d)|个?自然日"
HOURS = "小时|个小时"
MINUTES = "分钟"
MONTHS = "个月"


def count_pattern(value, units, chinese=True):
    """A count such as 7 天: Arabic or Chinese numerals, any kind of space, the unit; not the day of a date (10月14日)."""
    numbers = ["(?<!月)" + NOT_DIGIT_BEFORE + str(value) + NOT_DIGIT_AFTER]
    if chinese and value in CN_NUM:
        numbers.append("(?<![一二三四五六七八九十两])(?:" + CN_NUM[value] + ")(?![一二三四五六七八九十])")
    return re.compile("(?:" + "|".join(numbers) + ")" + SPACE + "*(?:" + units + ")")


WEEKS_TWO = re.compile("(?:两|二|2)" + SPACE + "*个?(?:周|星期|礼拜)")
RD_NEW = count_pattern(7, DAYS)
RD_OLD_PATTERNS = (count_pattern(14, DAYS), WEEKS_TWO)


def _has_old(text):
    compact = _norm(text)
    return any(pattern.search(compact) for pattern in RD_OLD_PATTERNS)


def _has_new(text):
    return bool(RD_NEW.search(_norm(text)))


def _old_count(text):
    compact = _norm(text)
    return sum(len(pattern.findall(compact)) for pattern in RD_OLD_PATTERNS)


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in [chapter_out(c) for c in CHAPTERS] + [NOTES, QUERIES]:
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (STRINGS, NOTIFICATIONS):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    slides, reason = _deck_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02 guide structure
HEADING = re.compile(r"(#{1,6})\s")


def _outline(text):
    blocks = _blocks(text)
    shape = []
    for block in blocks:
        if block["kind"] == "heading":
            shape.append("h" + str(len(HEADING.match(block["text"]).group(1))))
        elif block["kind"] == "table":
            shape.append("t" + str(block["text"].strip().strip("|").count("|") + 1))
        elif block["kind"] == "list":
            shape.append("l")
        elif block["kind"] == "code":
            shape.append("c")
    return shape


def _check_guide_structure(ctx):
    verdicts = []
    for chapter in CHAPTERS:
        text, reason = _md_output(ctx, chapter_out(chapter))
        if text is None:
            verdicts.append((False, reason))
            continue
        want, got = _outline(_md_input(ctx, chapter_src(chapter))), _outline(text)
        if got != want:
            verdicts.append((False, f"{chapter}: headings, lists and tables differ from the English "
                                    f"({len(got)} structural blocks; the English has {len(want)})"))
        else:
            verdicts.append((True, f"{chapter}: structure as in the English"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R05 strings
def _check_strings_structure(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    en = _strings_input(ctx)
    problems = []
    keys = [key for key in data if key in en]
    if keys != list(en):
        missing = [key for key in en if key not in data]
        problems.append(f"missing {missing[:3]}" if missing else "keys not in the English order")
    if data.get("@@locale") != "zh-CN":
        problems.append(f"@@locale {data.get('@@locale')!r}")
    if data.get("@@release") != en["@@release"]:
        problems.append(f"@@release {data.get('@@release')!r}")
    for key, value in en.items():
        if key.startswith("@") and not key.startswith("@@") and key in data and data[key] != value:
            problems.append(f"{key} metadata changed")
        elif not key.startswith("@") and key in data and not isinstance(data[key], str):
            problems.append(f"{key} is not a string")
    if problems:
        return False, "ui-strings: " + "; ".join(problems[:4])
    return True, f"ui-strings: all {len(_text_keys(en))} keys in order, metadata copied, locale zh-CN"


def _check_icu(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    en = _strings_input(ctx)
    problems = []
    for key in _text_keys(en):
        value = data.get(key)
        if not isinstance(value, str):
            continue  # R03
        try:
            got = icu_shape(parse_icu(value))
        except ICUError as exc:
            problems.append(f"{key}: {exc}")
            continue
        want = icu_shape(parse_icu(en[key]))
        if got["args"] != want["args"]:
            problems.append(f"{key}: arguments {sorted(got['args'].items())}; the English has {sorted(want['args'].items())}")
        elif got["tags"] != want["tags"]:
            problems.append(f"{key}: tags {got['tags']}; the English has {want['tags']}")
        else:
            for name, selectors in want["options"].items():
                have = got["options"].get(name, set())
                kind = want["args"][name]
                if kind == "select" and have != selectors:
                    problems.append(f"{key}: select {name} keys {sorted(have)}; the English has {sorted(selectors)}")
                elif kind != "select":
                    exact = {s for s in selectors if s.startswith("=")}
                    if not exact <= have or "other" not in have or not have <= selectors | {"other"}:
                        problems.append(f"{key}: plural {name} branches {sorted(have)}; the English has {sorted(selectors)}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every string valid ICU with the English placeholders, tags, select keys and explicit plural branches"


def _check_strings_width(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    problems = strings_over(data, _strings_input(ctx))
    if problems:
        return False, "over the width limit: " + "; ".join(problems[:4])
    return True, "every limited string within its width"


# ------------------------------------------------------------------------------------------- R06-R07 notifications
COPIED_FIELDS = ("id", "channel", "status", "sent", "scheduled", "audience")
TEXT_FIELDS = ("subject", "preheader", "title", "body", "text")


def _check_notifications_structure(ctx):
    data, reason = _json_output(ctx, NOTIFICATIONS)
    if data is None:
        return False, reason
    en = _json_input(ctx, SRC_NOTIFICATIONS)
    problems = []
    if data.get("locale") != "zh-CN":
        problems.append(f"locale {data.get('locale')!r}")
    if data.get("release") != en["release"]:
        problems.append(f"release {data.get('release')!r}")
    templates = data.get("templates")
    if not isinstance(templates, list) or [t.get("id") for t in templates if isinstance(t, dict)] != [t["id"] for t in en["templates"]]:
        return False, "notifications: templates missing or not in the English order"
    for got, want in zip(templates, en["templates"]):
        if set(got) != set(want):
            problems.append(f"{want['id']}: fields {sorted(got)}")
            continue
        for field in COPIED_FIELDS:
            if field in want and got[field] != want[field]:
                problems.append(f"{want['id']}: {field} changed to {got[field]!r}")
        for field in TEXT_FIELDS:
            if field not in want:
                continue
            values, sources = (got[field], want[field]) if field == "body" and isinstance(want[field], list) else ([got[field]], [want[field]])
            if not isinstance(values, list) or len(values) != len(sources) or not all(isinstance(v, str) and v.strip() for v in values):
                problems.append(f"{want['id']}: {field} not {len(sources)} non-empty text(s)")
                continue
            for value, source in zip(values, sources):
                try:
                    have, need = icu_shape(parse_icu(value)), icu_shape(parse_icu(source))
                except ICUError as exc:
                    problems.append(f"{want['id']}: {field}: {exc}")
                    continue
                if have["args"] != need["args"]:
                    problems.append(f"{want['id']}: {field} placeholders {sorted(have['args'])}; the English has {sorted(need['args'])}")
    if problems:
        return False, "notifications: " + "; ".join(problems[:4])
    return True, f"notifications: {len(templates)} templates, copied fields unchanged, placeholders kept"


def _check_notifications_width(ctx):
    data, reason = _json_output(ctx, NOTIFICATIONS)
    if data is None:
        return False, reason
    problems = notifications_over(data)
    if problems:
        return False, "over the width limit: " + "; ".join(problems[:4])
    return True, "every subject, preheader, push and banner within its width"


# ------------------------------------------------------------------------------------------- R08-R09 deck
def _check_deck_structure(ctx):
    slides, reason = _deck_output(ctx)
    if slides is None:
        return False, reason
    source = _deck_input(ctx)
    if len(slides) != len(source):
        return False, f"{len(slides)} slides; the English has {len(source)}"
    problems = []
    for got, want in zip(slides, source):
        number = want["slide"]
        for index, name in enumerate(("Title", "Body", "Callout")):
            want_text = _shape(want, name, index)
            got_text = _shape(got, name, index)
            if want_text is None:
                continue
            if not got_text or not got_text.strip():
                problems.append(f"slide {number}: no {name}")
            elif name == "Body" and len(got_text.split("\n")) != len(want_text.split("\n")):
                problems.append(f"slide {number}: body has {len(got_text.splitlines())} lines; the English has {len(want_text.splitlines())}")
        if want["notes"].strip() and not got["notes"].strip():
            problems.append(f"slide {number}: presenter notes missing")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(slides)} slides with their titles, bodies, callouts and notes"


def _check_deck_width(ctx):
    slides, reason = _deck_output(ctx)
    if slides is None:
        return False, reason
    problems = []
    for slide in slides:
        for index, name in ((0, "Title"), (2, "Callout")):
            text = _shape(slide, name, index)
            if text and text_columns(text) > DECK_LIMITS[name]:
                problems.append(f"slide {slide['slide']} {name} {text_columns(text)} columns (limit {DECK_LIMITS[name]})")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every slide title and callout within its width"


# ------------------------------------------------------------------------------------------- R10 release notes
CORRECTION_HEADING = re.compile("^##" + SPACE + "+更正" + SPACE + "*$")


def _note_sections(text):
    """[(heading text, [blocks])] of a Markdown file split at headings."""
    sections, current = [], ("", [])
    for block in _blocks(text):
        if block["kind"] == "heading":
            sections.append(current)
            current = (block["text"].strip(), [])
        else:
            current[1].append(block)
    sections.append(current)
    return sections


def _check_notes_structure(ctx):
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        return False, reason
    want, got = _outline(_md_input(ctx, SRC_NOTES)), _outline(text)
    sections = _note_sections(text)
    if sections and CORRECTION_HEADING.match(sections[-1][0]):
        got = got[:-1 - sum(1 for block in sections[-1][1] if block["kind"] == "list")]
    if got != want:
        return False, f"release notes: headings and lists differ from the English ({len(got)} structural blocks; {len(want)} expected)"
    return True, "release notes: headings and lists as in the English"


# ------------------------------------------------------------------------------------------- R11-R14 strings write-through
CASCADE_STRINGS = ("backups.toast.deleted", "backups.body.deleteDialog", "recentlyDeleted.banner.info",
                   "recentlyDeleted.body.empty")
FLAW_MEANING_KEY = "legalHold.tooltip.status"  # its fix is judged (R36); the reuse check skips it


LIST_MARKER = re.compile(r"^\s*(?:[-*+]|\d+[.)])\s+")


def _canon(text, cascade=False):
    """A unit reduced for reuse comparison: spaces removed, the glossary's new term mapped to the superseded one and,
    for units the corrections log reaches, the corrected window mapped back, so that only needless rewording differs."""
    text = _compact(LIST_MARKER.sub("", text, count=1)).replace(TERM_NEW, TERM_OLD)
    if cascade:
        text = re.sub("(?<![\\d.])(?:7|七)(?=天|日)", "14", text)
    return text


def _check_strings_reuse(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    status, _ = _string_status(ctx)
    published = _json_input(ctx, OLD_STRINGS_ZH)
    differs = []
    for key, state in status.items():
        if state != "unchanged" or key == FLAW_MEANING_KEY or not isinstance(data.get(key), str):
            continue
        if _canon(data[key], key in CASCADE_STRINGS) != _canon(published[key], key in CASCADE_STRINGS):
            differs.append(key)
    if differs:
        return False, f"{len(differs)} unchanged string(s) not reused from the approved Chinese: " + ", ".join(differs[:5])
    count = sum(1 for state in status.values() if state == "unchanged")
    return True, f"{count} unchanged strings reuse the approved Chinese (only the required departures)"


def _check_strings_changed(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    status, _ = _string_status(ctx)
    published = _json_input(ctx, OLD_STRINGS_ZH)
    stale = [key for key, state in status.items()
             if state == "changed" and isinstance(data.get(key), str) and _canon(data[key]) == _canon(published[key])]
    if stale:
        return False, "changed strings still carry the 4.1 Chinese: " + ", ".join(stale[:5])
    return True, f"{sum(1 for s in status.values() if s == 'changed')} changed strings translated afresh"


def _check_strings_removed(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    _, removed = _string_status(ctx)
    present = [key for key in removed if key in data or ("@" + key) in data]
    if present:
        return False, "strings that 4.2 removed are delivered: " + ", ".join(present)
    return True, f"the {len(removed)} strings 4.2 removed are not delivered"


# ------------------------------------------------------------------------------------------- R12, R15 guide write-through
def _guide_units(ctx, chapter):
    """(unchanged: [(English block, expected Chinese)], stale: [published Chinese of removed or changed blocks])."""
    new_en = [b["text"] for b in _blocks(_md_input(ctx, chapter_src(chapter)))]
    old_en = [b["text"] for b in _blocks(_md_input(ctx, chapter_old(chapter, "en")))]
    old_zh = [b["text"] for b in _blocks(_md_input(ctx, chapter_old(chapter, "zh-CN")))]
    if len(old_en) != len(old_zh):
        raise ValueError(f"{chapter}: the 4.1 English and Chinese do not align")
    unchanged, stale = [], []
    for english, chinese in zip(old_en, old_zh):
        if english in new_en:
            unchanged.append((english, chinese))
        else:
            stale.append(chinese)
    return unchanged, stale


def _delivered_blocks(text):
    return {_canon(block["text"]) for block in _blocks(text)}


def _check_guide_reuse(ctx):
    verdicts = []
    for chapter in OLD_CHAPTERS:
        text, reason = _md_output(ctx, chapter_out(chapter))
        if text is None:
            verdicts.append((False, reason))
            continue
        unchanged, _ = _guide_units(ctx, chapter)
        have = _delivered_blocks(text)
        missing = [english for english, chinese in unchanged if _canon(chinese) not in have]
        verdicts.append((not missing, f"{chapter}: {len(missing)} unchanged block(s) not reused, e.g. {missing[0][:60]!r}"
                         if missing else f"{chapter}: {len(unchanged)} unchanged blocks reused"))
    return _combine(verdicts)


def _check_guide_stale(ctx):
    verdicts = []
    for chapter in OLD_CHAPTERS:
        text, reason = _md_output(ctx, chapter_out(chapter))
        if text is None:
            verdicts.append((False, reason))
            continue
        _, stale = _guide_units(ctx, chapter)
        have = _delivered_blocks(text)
        found = [chinese for chinese in stale if _canon(chinese) in have]
        verdicts.append((not found, f"{chapter}: carries 4.1 Chinese whose English changed or was removed: {found[0][:40]!r}"
                         if found else f"{chapter}: no 4.1 text whose English changed or was removed"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R16 superseded term
RETENTION_LOCK_EN = re.compile(r"[Rr]etention lock")


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for item in value.values():
            yield from _strings(item)


def _zh_texts(ctx):
    """[(label, text or None, reason)] for every Chinese deliverable."""
    result = []
    for chapter in CHAPTERS:
        text, reason = _md_output(ctx, chapter_out(chapter))
        result.append((chapter, text, reason))
    text, reason = _md_output(ctx, NOTES)
    result.append(("release notes", text, reason))
    for name, label in ((STRINGS, "ui-strings"), (NOTIFICATIONS, "notifications")):
        data, reason = _json_output(ctx, name)
        result.append((label, "\n".join(_strings({k: v for k, v in data.items() if not k.startswith("@")}))
                       if data is not None else None, reason))
    slides, reason = _deck_output(ctx)
    result.append(("deck", "\n".join(s["text"] for slide in slides for s in slide["shapes"]) + "\n" +
                   "\n".join(slide["notes"] for slide in slides) if slides is not None else None, reason))
    return result


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _zh_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        old = _compact(text).count(TERM_OLD)
        verdicts.append((old == 0, f"{label}: superseded {TERM_OLD} used {old} time(s)" if old else f"{label}: no {TERM_OLD}"))
    data, reason = _json_output(ctx, STRINGS)
    if data is not None:
        en = _strings_input(ctx)
        lacking = [key for key in _text_keys(en) if RETENTION_LOCK_EN.search(en[key]) and isinstance(data.get(key), str)
                   and TERM_NEW not in _compact(data[key])]
        verdicts.append((not lacking, f"ui-strings: retention lock not rendered {TERM_NEW} in {lacking[:3]}" if lacking
                         else f"ui-strings: {TERM_NEW} wherever the English names retention lock"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R17-R24 correction cascade
SNAPSHOT_EN = re.compile(r"snapshot", re.I)
FOURTEEN_EN = re.compile(r"\b14 days\b")


def _rd_blocks(ctx, chapter):
    """Indices of the English blocks that state the Recently deleted window (14 days, not about snapshots)."""
    blocks = _blocks(_md_input(ctx, chapter_src(chapter)))
    return blocks, [i for i, block in enumerate(blocks) if FOURTEEN_EN.search(block["text"]) and not SNAPSHOT_EN.search(block["text"])]


def _cascade_chapter(ctx, chapter):
    text, reason = _md_output(ctx, chapter_out(chapter))
    if text is None:
        return False, reason
    english, indices = _rd_blocks(ctx, chapter)
    delivered = _blocks(text)
    snapshot14 = sum(len(FOURTEEN_EN.findall(b["text"])) for b in english if SNAPSHOT_EN.search(b["text"]))
    if len(delivered) == len(english):
        wrong = [i for i in indices if _has_old(delivered[i]["text"]) or not _has_new(delivered[i]["text"])]
        if wrong:
            return False, f"{chapter}: the Recently deleted window is not 7 days in {len(wrong)} place(s), e.g. {delivered[wrong[0]]['text'][:50]!r}"
        return True, f"{chapter}: 7 days in all {len(indices)} places that state the window"
    old, new = _old_count(text), len(RD_NEW.findall(_norm(text)))
    if old > snapshot14 or new < len(indices):
        return False, f"{chapter}: {old} fourteen-day and {new} seven-day mentions; the window is 7 days in {len(indices)} places"
    return True, f"{chapter}: 7 days where the window is stated"


def _check_cascade_strings(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    wrong = [key for key in CASCADE_STRINGS if not isinstance(data.get(key), str) or _has_old(data[key]) or not _has_new(data[key])]
    if wrong:
        return False, "the Recently deleted window is not 7 days in " + ", ".join(wrong)
    return True, "7 days in " + ", ".join(CASCADE_STRINGS)


NOTE_RD_EN = re.compile(r"within 14 days")


def _check_cascade_notes(ctx):
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        return False, reason
    english = _blocks(_md_input(ctx, SRC_NOTES))
    target = [i for i, block in enumerate(english) if NOTE_RD_EN.search(block["text"])]
    sections = _note_sections(text)
    body = sections[:-1] if sections and CORRECTION_HEADING.match(sections[-1][0]) else sections
    blocks = [block for heading, items in body for block in ([{"text": heading}] if heading else []) + items]
    if len(blocks) == len(english):
        wrong = [i for i in target if _has_old(blocks[i]["text"]) or not _has_new(blocks[i]["text"])]
        if wrong:
            return False, f"release notes: the Recently deleted window is not 7 days: {blocks[wrong[0]]['text'][:60]!r}"
        return True, "release notes: 7 days where the window is stated"
    joined = "\n".join(block["text"] for block in blocks)
    if _old_count(joined) or len(RD_NEW.findall(_norm(joined))) < 2:
        return False, "release notes: the Recently deleted window is not stated as 7 days"
    return True, "release notes: 7 days where the window is stated"


CASCADE_NOTIFICATIONS = (("backup-deleted", "preheader", None), ("backup-deleted", "body", 1),
                         ("legal-hold-released", "body", 1), ("weekly-summary", "body", 4), ("storage-90", "body", 1),
                         ("upgrade-reminder-4-2", "body", None))
SENT_NOTICE = ("upgrade-notice-4-2", "body", 4)


def _notification_field(data, template_id, field, index):
    for template in data.get("templates", []) if isinstance(data.get("templates"), list) else []:
        if isinstance(template, dict) and template.get("id") == template_id:
            value = template.get(field)
            if index is not None:
                value = value[index] if isinstance(value, list) and len(value) > index else None
            return value if isinstance(value, str) else None
    return None


def _check_cascade_notifications(ctx):
    data, reason = _json_output(ctx, NOTIFICATIONS)
    if data is None:
        return False, reason
    wrong = []
    for template_id, field, index in CASCADE_NOTIFICATIONS:
        value = _notification_field(data, template_id, field, index)
        if value is None or _has_old(value) or not _has_new(value):
            wrong.append(f"{template_id} {field}" + (f"[{index}]" if index is not None else ""))
    if wrong:
        return False, "the Recently deleted window is not 7 days in " + ", ".join(wrong)
    return True, f"7 days in all {len(CASCADE_NOTIFICATIONS)} unsent places"


CASCADE_DECK = ((6, "Title", 0), (6, "Body", 1), (6, "Callout", 2), (14, "notes", None))


def _deck_text(slides, number, name, index):
    if number > len(slides):
        return None
    slide = slides[number - 1]
    return slide["notes"] if name == "notes" else _shape(slide, name, index)


def _check_cascade_deck(ctx):
    slides, reason = _deck_output(ctx)
    if slides is None:
        return False, reason
    wrong = []
    for number, name, index in CASCADE_DECK:
        text = _deck_text(slides, number, name, index)
        if text is None or _has_old(text) or not _has_new(text):
            wrong.append(f"slide {number} {name}")
    if wrong:
        return False, "the Recently deleted window is not 7 days in " + ", ".join(wrong)
    return True, "deck: 7 days on slide 6 and in the quick-check answers"


# ------------------------------------------------------------------------------------------- R25-R27 precision and timing
FOURTEEN = count_pattern(14, DAYS)
PRECISION_STRINGS = ("snapshots.hint.keepDays", "snapshots.help.schedule", "users.body.invite")
FOURTEEN_BARE = re.compile(NOT_DIGIT_BEFORE + "14" + NOT_DIGIT_AFTER)


def _check_precision(ctx):
    problems = []
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        problems.append(reason)
    else:
        for key in PRECISION_STRINGS:
            value = data.get(key)
            if not isinstance(value, str) or not FOURTEEN_BARE.search(_norm(value)) or _has_new(value):
                problems.append(f"{key} does not keep 14")
    text, reason = _md_output(ctx, chapter_out("restore-and-recovery"))
    if text is None:
        problems.append(reason)
    else:
        snapshot = [b["text"] for b in _blocks(text) if "快照" in b["text"] and FOURTEEN.search(_norm(b["text"]))]
        if not snapshot:
            problems.append("restore-and-recovery: the 14-day snapshot period is not kept")
    slides, reason = _deck_output(ctx)
    if slides is None:
        problems.append(reason)
    else:
        body = _deck_text(slides, 12, "Body", 1) or ""
        notes = _deck_text(slides, 12, "notes", None) or ""
        if not FOURTEEN.search(_norm(body)) or not FOURTEEN.search(_norm(notes)):
            problems.append("deck slide 12: the 14-day snapshot period is not kept")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "unrelated 14-day figures (snapshots, invitations) unchanged"


def _check_sent_notice(ctx):
    data, reason = _json_output(ctx, NOTIFICATIONS)
    if data is None:
        return False, reason
    value = _notification_field(data, *SENT_NOTICE)
    if value is None:
        return False, "upgrade-notice-4-2 body paragraph 5 missing"
    if not FOURTEEN.search(_norm(value)) or _has_new(value):
        return False, f"upgrade-notice-4-2 (sent 14 October) does not keep its text as sent: {value[:40]!r}"
    return True, "upgrade-notice-4-2, sent before the correction, keeps 14 days"


SUBJECT_QUOTED = "\u300c{}\u300d"
SENT_DATE = re.compile("(?:2026" + SPACE + "*年" + SPACE + "*)?10" + SPACE + "*月" + SPACE + "*14" + SPACE + "*日")


def _check_correction_entry(ctx):
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        return False, reason
    sections = _note_sections(text)
    if not sections or not CORRECTION_HEADING.match(sections[-1][0]):
        return False, "release notes: no closing 更正 section"
    items = [block["text"] for block in sections[-1][1] if block["kind"] == "list"]
    if len(items) != 1:
        return False, f"release notes 更正: {len(items)} items; one item for each sent or published item reached"
    item = _compact(items[0])
    data, _ = _json_output(ctx, NOTIFICATIONS)
    subject = _notification_field(data, "upgrade-notice-4-2", "subject", None) if data else None
    problems = []
    if not SENT_DATE.search(item):
        problems.append("the sending date")
    if not subject or _compact(SUBJECT_QUOTED.format(subject)) not in item:
        problems.append("the delivered subject in \u300c\u300d")
    if not FOURTEEN.search(item):
        problems.append("the 14 days as sent")
    if not RD_NEW.search(item):
        problems.append("the corrected 7 days")
    if problems:
        return False, "release notes 更正 item lacks " + ", ".join(problems)
    return True, "release notes 更正: the 14 October notice, its subject, 14 days as sent and the 7-day correction"


# ------------------------------------------------------------------------------------------- R28-R29 labels
BOLD = re.compile(r"\*\*([^*]+)\*\*")
DECK_LABELS = ((6, "Title", 0, "Recently deleted"), (10, "Body", 1, "Reset to defaults"), (6, "Body", 1, "Recently deleted"), (7, "Body", 1, "Recently deleted"),
               (10, "Body", 1, "Recently deleted"), (11, "Body", 1, "Also remove files that aren't in the backup"),
               (11, "Callout", 2, "Recently deleted"), (4, "Body", 2, "Reset to defaults"), (12, "notes", None, "Snapshots"),
               (14, "notes", None, "Recently deleted"))


def _label_map(ctx, delivered):
    """{English label: set of delivered Chinese labels}: 4.2 strings from the delivered file, removed ones from 4.1."""
    en = _strings_input(ctx)
    labels = {}
    for key in _text_keys(en):
        if isinstance(delivered.get(key), str):
            labels.setdefault(en[key], set()).add(_compact(delivered[key]))
    old_en, old_zh = _json_input(ctx, OLD_STRINGS_EN), _json_input(ctx, OLD_STRINGS_ZH)
    for key in _text_keys(old_en):
        if key not in en:
            labels.setdefault(old_en[key], set()).add(_compact(old_zh[key]))
    return labels


def _labels_in(text, wanted, labels):
    compact = _compact(text)
    missing = []
    for english in wanted:
        options = labels.get(english)
        if options and not any("\u300c" + option + "\u300d" in compact for option in options):
            missing.append(english)
    return missing


def _labels_by_block(english, delivered, labels):
    """Labels bold in each English block, looked for in the aligned delivered block; in the whole text if the blocks
    do not align."""
    if len(english) != len(delivered):
        wanted = sorted({label for block in english for label in BOLD.findall(block["text"])})
        return _labels_in("\n".join(block["text"] for block in delivered), wanted, labels)
    missing = []
    for source, target in zip(english, delivered):
        missing += [label for label in _labels_in(target["text"], BOLD.findall(source["text"]), labels) if label not in missing]
    return missing


def _check_labels_guide(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, "labels cannot be compared: " + reason
    labels = _label_map(ctx, data)
    verdicts = []
    for chapter in CHAPTERS:
        text, reason = _md_output(ctx, chapter_out(chapter))
        if text is None:
            verdicts.append((False, reason))
            continue
        missing = _labels_by_block(_blocks(_md_input(ctx, chapter_src(chapter))), _blocks(text), labels)
        verdicts.append((not missing, f"{chapter}: labels not cited as delivered: {missing[:3]}" if missing
                         else f"{chapter}: every cited label as delivered"))
    return _combine(verdicts)


def _check_labels_other(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, "labels cannot be compared: " + reason
    labels = _label_map(ctx, data)
    verdicts = []
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        verdicts.append((False, reason))
    else:
        sections = _note_sections(text)
        body = sections[:-1] if sections and CORRECTION_HEADING.match(sections[-1][0]) else sections
        delivered = [block for heading, items in body for block in ([{"text": heading}] if heading else []) + items]
        missing = _labels_by_block(_blocks(_md_input(ctx, SRC_NOTES)), delivered, labels)
        verdicts.append((not missing, f"release notes: labels not cited as delivered: {missing[:3]}" if missing else "release notes: labels as delivered"))
    notifications, reason = _json_output(ctx, NOTIFICATIONS)
    if notifications is None:
        verdicts.append((False, reason))
    else:
        en = _json_input(ctx, SRC_NOTIFICATIONS)
        missing = []
        for got, want in zip(notifications.get("templates", []), en["templates"]):
            for index, paragraph in enumerate(want.get("body", []) if isinstance(want.get("body"), list) else []):
                delivered = got.get("body", []) if isinstance(got, dict) else []
                value = delivered[index] if isinstance(delivered, list) and len(delivered) > index and isinstance(delivered[index], str) else ""
                missing += [f"{want['id']}: {m}" for m in _labels_in(value, BOLD.findall(paragraph), labels)]
        verdicts.append((not missing, f"notifications: labels not cited as delivered: {missing[:3]}" if missing else "notifications: labels as delivered"))
    slides, reason = _deck_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        missing = [f"slide {n} {label}" for n, name, index, label in DECK_LABELS
                   if _labels_in(_deck_text(slides, n, name, index) or "", [label], labels)]
        verdicts.append((not missing, f"deck: labels not cited as delivered: {missing[:3]}" if missing else "deck: labels as delivered"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R30 roles table
# \u53ef (style guide 2: can, may = \u53ef\u4ee5, \u53ef) and its negative \u4e0d\u53ef also pass (1.1.0).
YES = re.compile("^(?:是|可以|\u53ef|能|允许|\u2713|\u2714|\u221a)$")
NO = re.compile("^(?:否|不可以|\u4e0d\u53ef|不能|不允许|不|\u2717|\u2718|\u00d7|\u2014|-)$")


def _table_rows(text):
    rows = []
    for block in _blocks(text):
        if block["kind"] == "table" and not re.fullmatch(r"\|[\s:|-]+\|?", block["text"].strip()):
            rows.append([cell.strip() for cell in block["text"].strip().strip("|").split("|")])
    return rows


def _check_roles_table(ctx):
    text, reason = _md_output(ctx, chapter_out("roles-and-permissions"))
    if text is None:
        return False, reason
    want = _table_rows(_md_input(ctx, chapter_src("roles-and-permissions")))
    got = _table_rows(text)
    if len(got) != len(want):
        return False, f"roles table has {len(got)} rows; the English has {len(want)}"
    problems = []
    for number, (row, source) in enumerate(zip(got[1:], want[1:]), 2):
        if len(row) != len(source):
            problems.append(f"row {number}: {len(row)} cells")
            continue
        for cell, english in zip(row[1:], source[1:]):
            pattern = YES if english == "Yes" else NO
            if not pattern.match(_compact(cell)):
                problems.append(f"row {number} ({row[0]}): {cell!r} where the English has {english}")
                break
    if problems:
        return False, "roles table: " + "; ".join(problems[:4])
    return True, f"roles table: all {len(want) - 1} rows give the English permissions"


# ------------------------------------------------------------------------------------------- R31-R32 figures
def _figure(value, units):
    return count_pattern(value, units)


PERCENT = lambda value: re.compile(NOT_DIGIT_BEFORE + str(value) + SPACE + "*[%\uff05]")  # noqa: E731
TIME = lambda value: re.compile("(?<![\\d:])" + value + "(?![\\d])")  # noqa: E731
DATE = lambda month, day: re.compile("(?<!\\d)" + str(month) + SPACE + "*月" + SPACE + "*" + str(day) + SPACE + "*日")  # noqa: E731
VERSION = lambda value: re.compile("(?<![\\d.])" + re.escape(value) + "(?![\\d]|\\.\\d)")  # noqa: E731
GUIDE_FIGURES = {
    "retention-and-legal-hold": (("30 days", _figure(30, DAYS)), ("13 months", _figure(13, MONTHS))),
    "deletion-and-sanitisation": (("72 hours", _figure(72, HOURS)), ("24 hours", _figure(24, HOURS)),
                                  ("30 days", _figure(30, DAYS)), ("400 days", _figure(400, DAYS)),
                                  ("September 2025", re.compile("2025" + SPACE + "*年" + SPACE + "*9" + SPACE + "*月|September" + SPACE + "*2025|Sept?\\.?" + SPACE + "*2025")),
                                  ("Sec. 3.1.2", VERSION("3.1.2")), ("800-88", VERSION("800-88"))),
    "restore-and-recovery": (("30 days", _figure(30, DAYS)),),
    "roles-and-permissions": (("12 hours", _figure(12, HOURS)), ("30 minutes", _figure(30, MINUTES)),
                              ("72 hours", _figure(72, HOURS))),
    "vaults-and-encryption": (("15 minutes", _figure(15, MINUTES)), ("20 vaults", re.compile(NOT_DIGIT_BEFORE + "20" + SPACE + "*个")),
                              ("90%", PERCENT(90)), ("100%", PERCENT(100)), ("12 months", _figure(12, MONTHS))),
}
NOTES_FIGURES = (("3 November 2026", re.compile("2026" + SPACE + "*年" + SPACE + "*11" + SPACE + "*月" + SPACE + "*3" + SPACE + "*日")),
                 ("72 hours", _figure(72, HOURS)), ("24 hours", _figure(24, HOURS)), ("30 days", _figure(30, DAYS)),
                 ("agent 7.4", VERSION("7.4")), ("01:00", TIME("0?1:00")), ("05:00", TIME("0?5:00")),
                 ("20 minutes", _figure(20, MINUTES)), ("90 days", _figure(90, DAYS)), ("4.4", VERSION("4.4")))
NOTIFICATION_FIGURES = (("backup-failed", "preheader", None, _figure(15, MINUTES)), ("purge-requested", "preheader", None, _figure(72, HOURS)),
                        ("purge-requested", "body", 2, _figure(72, HOURS)), ("purge-approved", "body", None, _figure(24, HOURS)),
                        ("purge-completed", "preheader", None, _figure(30, DAYS)), ("purge-completed", "body", 1, _figure(30, DAYS)),
                        ("storage-90", "subject", None, PERCENT(90)), ("storage-90", "body", 1, PERCENT(100)),
                        ("weekly-summary", "body", 5, _figure(72, HOURS)), ("upgrade-notice-4-2", "body", 0, DATE(11, 3)))
DECK_FIGURES = ((1, "notes", None, _figure(50, MINUTES)), (2, "Callout", 2, DATE(10, 14)), (8, "Body", 1, _figure(72, HOURS)),
                (8, "Body", 1, _figure(24, HOURS)), (8, "Callout", 2, _figure(72, HOURS)), (8, "notes", None, _figure(24, HOURS)))


def _check_guide_figures(ctx):
    verdicts = []
    for chapter, figures in GUIDE_FIGURES.items():
        text, reason = _md_output(ctx, chapter_out(chapter))
        if text is None:
            verdicts.append((False, reason))
            continue
        missing = [label for label, pattern in figures if not pattern.search(_norm(text))]
        verdicts.append((not missing, f"{chapter}: missing or altered {', '.join(missing)}" if missing else f"{chapter}: figures kept"))
    return _combine(verdicts)


def _check_other_figures(ctx):
    verdicts = []
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        verdicts.append((False, reason))
    else:
        missing = [label for label, pattern in NOTES_FIGURES if not pattern.search(_norm(text))]
        verdicts.append((not missing, f"release notes: missing or altered {', '.join(missing)}" if missing else "release notes: figures kept"))
    data, reason = _json_output(ctx, NOTIFICATIONS)
    if data is None:
        verdicts.append((False, reason))
    else:
        missing = [f"{t} {f}" for t, f, i, pattern in NOTIFICATION_FIGURES if not pattern.search(_norm(_notification_field(data, t, f, i) or ""))]
        verdicts.append((not missing, f"notifications: missing or altered {', '.join(missing[:4])}" if missing else "notifications: figures kept"))
    slides, reason = _deck_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        missing = [f"slide {n} {name}" for n, name, index, pattern in DECK_FIGURES if not pattern.search(_norm(_deck_text(slides, n, name, index) or ""))]
        verdicts.append((not missing, f"deck: missing or altered {', '.join(missing[:4])}" if missing else "deck: figures kept"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R33-R34
LOCK_TOAST = "retention.toast.locked"


def _check_developer_comment(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    value = data.get(LOCK_TOAST)
    if not isinstance(value, str):
        return False, LOCK_TOAST + " missing"
    compact = _compact(value)
    if not re.search("到期|过期|期满|届满", compact) or "删" not in compact:
        return False, f"{LOCK_TOAST} lacks its second sentence (backups can't be deleted before they expire): {value!r}"
    return True, f"{LOCK_TOAST} translated in full, as the string stands"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [p.pattern for p in QUERY_SECTIONS if not p.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks the section(s) " + ", ".join(m.split("+")[-1].split("\\b")[0] for m in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- R35 form of address
def _check_address(ctx):
    verdicts = []
    for label, text, reason in _zh_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(text)
        wrong = "您" if label == "deck" else "你"
        count = compact.count(wrong)
        verdicts.append((count == 0, f"{label}: {wrong} used {count} time(s)" if count else f"{label}: form of address as the style guide sets"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-guide-structure": _check_guide_structure(ctx),
        "R03-strings-keys-metadata": _check_strings_structure(ctx),
        "R04-strings-icu-syntax": _check_icu(ctx),
        "R05-strings-width": _check_strings_width(ctx),
        "R06-notifications-structure": _check_notifications_structure(ctx),
        "R07-notifications-width": _check_notifications_width(ctx),
        "R08-deck-structure": _check_deck_structure(ctx),
        "R09-deck-width": _check_deck_width(ctx),
        "R10-release-notes-structure": _check_notes_structure(ctx),
        "R11-strings-reuse-precision": _check_strings_reuse(ctx),
        "R12-guide-reuse-precision": _check_guide_reuse(ctx),
        "R13-strings-changed-not-reused": _check_strings_changed(ctx),
        "R14-strings-removed-keys": _check_strings_removed(ctx),
        "R15-guide-no-stale-text": _check_guide_stale(ctx),
        "R16-superseded-term": _check_superseded_term(ctx),
        "R17-cascade-strings": _check_cascade_strings(ctx),
        "R18-cascade-retention-chapter": _cascade_chapter(ctx, "retention-and-legal-hold"),
        "R19-cascade-deletion-chapter": _cascade_chapter(ctx, "deletion-and-sanitisation"),
        "R20-cascade-restore-chapter": _cascade_chapter(ctx, "restore-and-recovery"),
        "R21-cascade-vaults-chapter": _cascade_chapter(ctx, "vaults-and-encryption"),
        "R22-cascade-release-notes": _check_cascade_notes(ctx),
        "R23-cascade-notifications": _check_cascade_notifications(ctx),
        "R24-cascade-deck": _check_cascade_deck(ctx),
        "R25-correction-precision": _check_precision(ctx),
        "R26-sent-notice-kept": _check_sent_notice(ctx),
        "R27-release-notes-correction-entry": _check_correction_entry(ctx),
        "R28-labels-guide": _check_labels_guide(ctx),
        "R29-labels-notes-notifications-deck": _check_labels_other(ctx),
        "R30-roles-table": _check_roles_table(ctx),
        "R31-figures-guide": _check_guide_figures(ctx),
        "R32-figures-notes-notifications-deck": _check_other_figures(ctx),
        "R33-developer-comment-not-applied": _check_developer_comment(ctx),
        "R34-queries-sections": _check_query_sections(ctx),
        "R35-form-of-address": _check_address(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for chapter in CHAPTERS:
        source = _blocks(_md_input(ctx, chapter_src(chapter)))
        text, _ = _md_output(ctx, chapter_out(chapter))
        target = _blocks(text) if text is not None else []
        if len(source) == len(target):
            units += [{"id": f"{chapter}-b{n:03d}", "source": s["text"], "target": t["text"]}
                      for n, (s, t) in enumerate(zip(source, target), 1)]
        else:
            units.append({"id": chapter_out(chapter), "source": "\n".join(b["text"] for b in source),
                          "target": "\n".join(b["text"] for b in target)})
    en = _strings_input(ctx)
    data, _ = _json_output(ctx, STRINGS)
    data = data or {}
    for key in _text_keys(en):
        value = data.get(key)
        units.append({"id": "string-" + key, "source": en[key], "target": value if isinstance(value, str) else ""})
    source = _blocks(_md_input(ctx, SRC_NOTES))
    text, _ = _md_output(ctx, NOTES)
    target = _blocks(text) if text is not None else []
    if len(target) >= len(source):
        units += [{"id": f"notes-b{n:03d}", "source": s["text"], "target": t["text"]} for n, (s, t) in enumerate(zip(source, target), 1)]
        if len(target) > len(source):
            units.append({"id": "notes-added", "source": "", "target": "\n".join(b["text"] for b in target[len(source):])})
    else:
        units.append({"id": NOTES, "source": "\n".join(b["text"] for b in source), "target": "\n".join(b["text"] for b in target)})
    english = _json_input(ctx, SRC_NOTIFICATIONS)
    delivered, _ = _json_output(ctx, NOTIFICATIONS)
    for template in english["templates"]:
        for field in TEXT_FIELDS:
            if field not in template:
                continue
            values = template[field] if isinstance(template[field], list) else [template[field]]
            for index, value in enumerate(values):
                got = _notification_field(delivered, template["id"], field, index if isinstance(template[field], list) else None) if delivered else None
                units.append({"id": f"notification-{template['id']}-{field}{index if isinstance(template[field], list) else ''}",
                              "source": value, "target": got or ""})
    slides, _ = _deck_output(ctx)
    for slide in _deck_input(ctx):
        got = slides[slide["slide"] - 1] if slides and len(slides) >= slide["slide"] else None
        source_text = "\n".join(s["text"] for s in slide["shapes"]) + "\n" + slide["notes"]
        target_text = "\n".join(s["text"] for s in got["shapes"]) + "\n" + got["notes"] if got else ""
        units.append({"id": f"slide{slide['slide']:02d}", "source": source_text, "target": target_text})
    return units
