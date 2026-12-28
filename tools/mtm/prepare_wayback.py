"""Read-only Wayback replays and explicit, local-only browser downloads."""
import os
import re
import stat
from datetime import datetime

from .prepare_extract import PageText
from .prepare_template import passage


MAX_HTML = 2 * 1024 * 1024
CAPTURES = {
    1: "20250427140814", 3: "20261118231650", 5: "20260910211418", 6: "20260109073802",
    7: "20241211225917", 9: "20260106035756", 10: "20261013000921", 13: "20261119152621",
    16: "20250328180737", 18: "20250618144823", 19: "20260119022103", 20: "20260118231222",
    21: "20250618153328", 22: "20250618150040", 23: "20260722053440", 24: "20261118204104",
    30: "20240706072947", 36: "20260711050344", 37: "20250901052949", 38: "20250901234038",
}
HTTP_ORIGINALS = {9, 16, 18, 19, 20}
REPLAY_BACKUPS = {102: ('20261213051354',)}
EDITION = {
    6: (
        (296, 34, "2db30b20c0c7b570dcc9355d4f24cc8ff013a555b66eaed5032cc4b5bee7c335"),
        (577, 102, "64878a66a862d03eb1448416056bf497c21726e9bfc3975655f03358199014e2"),
    ),
    18: (
        (72, 18, "929d807881da87ad4ea2add4ea309158be29d9dc74b4fccc265a9740b04932c1"),
        (93, 10, "3a97afc7860e78d97838789682cf8c12b67b3fe59080db15756f6731afacdefb"),
        (108, 16, "480fb7566068e1765b65607261d1fef111d4155cd36e8a72a5b90fa415f721ac"),
    ),
    21: (
        (72, 23, "b6f272d308c709c427318f9b26b22bacf4e7c67f89a2afd83c7ceb6615163f3d"),
        (98, 10, "e2253a7b35209fee4e5575be350e293ff74ab7a1b8c3f658012a281f7bf8f18c"),
        (113, 16, "480fb7566068e1765b65607261d1fef111d4155cd36e8a72a5b90fa415f721ac"),
    ),
}
REPLAY_EDITION = {
    3: ((82, 44, "ae25b749a2139ac6cdd27fe91b1de79bebac9a59afb3e04c49ed80dcbc16f935"),),
    5: ((219, 19, "e42347a43973c9806ae9c9dddc68c5f0e08165c20ac573f9d23dfc09329cba11"),),
    7: (
        (115, 31, "91fa2eaa63368f265d1a33e064484186e735987f1910fb13e33027e57953fc9b"),
        (205, 18, "88241833bcc1d6d7586426837266feed4d4bb9381545f73973cfcf5e137acc11"),
    ),
    9: ((149, 27, "b7763e86112c95a91759cc48321550a6aab08fc9aff3ce28b339c83311a1b6c5"),),
    10: ((0, 47, "86b45516ea7acde4e8b38bf12b4d447ae49142fb6fff53e022541d1544b3e0b7"),),
    13: (
        (68, 27, "8b21b7053f40e141089f5de48b5a05235678095bc7eb924702e0d3e0fa2eccec"),
        (302, 35, "9add699fedf20d9d3df592154191c7c3e8712d0631ac5df2105e4ab9f870688a"),
    ),
    19: ((72, 61, "b36c0113a62365fdfae15466a67fc24bafd207a7dea2eb37b8dbd291e794b2ef"),),
    20: ((72, 61, "c3109cb9aabc10ab02bc988450ef7953c1146a6e3ccc9f4758d8d8f70c9ff3fc"),),
    22: ((72, 60, "47c3ff3f621a189266e995b2ff75655791499d73810b813cd6dee16cb316cdb5"),),
    23: ((117, 75, "215666efb7e553fdd8712e1a20a77659cdca971ca3af05441b3d70b56067aa9c"),),
    36: ((27, 59, "3c35c831932e57ceb380bb04a5f15666b314bed49a6dee77805f104fa1e2c848"),),
}
SHANGHAI_REVISION = (538, 17, "2bdb83de3cf2fb67f84aaddc8af2e004febd9e68789a4c3d632f14f55e6d559f")
SAVED_FROM = re.compile(r"\s*saved from url=(?:\([0-9]+\))?(\S+)\s*", re.I)
CHINESE_ENCODING = re.compile(rb'''charset\s*=\s*["']?(?:gbk|gb2312|gb18030)\b''', re.I)


def replay_url(row, original, stamp=None):
    if stamp is None:
        stamp = CAPTURES[row]
        if row in HTTP_ORIGINALS:
            original = original.replace("https://", "http://", 1)
    identity = row == 30 and stamp == "20240706072947" and original.startswith("https://")
    return f"https://web.archive.org/web/{stamp}{'id_' if identity else ''}/{original}"


def replay_timestamp(address, original, *, row=None):
    match = re.fullmatch(r"https://web\.archive\.org/web/([0-9]{14})(id_)?/https?://(.+)", address)
    if not match or match[3] != original.partition("://")[2]:
        raise ValueError("not an exact replay of this source")
    if match[2] and address != replay_url(row, original, match[1]):
        raise ValueError("not an exact replay of this source")
    datetime.strptime(match[1], "%Y%m%d%H%M%S")
    return match[1]


def verify_edition(row, text, *, backup=False, replay=False):
    markers = EDITION.get(row, ())
    if replay:
        markers += REPLAY_EDITION.get(row, ())
    if row == 6 and backup:
        markers = (SHANGHAI_REVISION, EDITION[6][1])
    for marker in markers:
        try:
            passage(text, (row, *marker))
        except ValueError:
            raise ValueError(f"source {row}: edition not confirmed") from None


def read_saved(directory, row, kind="html", limit=MAX_HTML):
    if type(row) is not int or row < 1 or kind not in ("html", "pdf", "docx"):
        raise ValueError("invalid local source filename")
    filename = f"{row}.{kind}"
    try:
        folder = os.open(directory, os.O_RDONLY | os.O_NOFOLLOW | os.O_DIRECTORY)
        try:
            descriptor = os.open(filename, os.O_RDONLY | os.O_NONBLOCK | os.O_NOFOLLOW, dir_fd=folder)
        finally:
            os.close(folder)
        try:
            if not stat.S_ISREG(os.fstat(descriptor).st_mode):
                raise ValueError(f"not a regular file: {filename}")
            with open(descriptor, "rb", closefd=False) as stream:
                raw = stream.read(limit + 1)
        finally:
            os.close(descriptor)
    except OSError:
        raise ValueError(f"missing or unreadable {filename}") from None
    if len(raw) > limit:
        raise ValueError(f"oversized {filename}")
    return raw


class SnapshotPage(PageText):
    def __init__(self):
        super().__init__()
        self.has_html = False
        self.saved_from = None

    def handle_comment(self, data):
        if not self.has_html and self.saved_from is None:
            match = SAVED_FROM.fullmatch(data)
            if match:
                self.saved_from = match.group(1)

    def handle_starttag(self, tag, attrs):
        if tag in ("html", "body", "article", "main", "p", "div"):
            self.has_html = True
        super().handle_starttag(tag, attrs)


def snapshot_text(raw, address):
    if len(raw) > MAX_HTML or raw.startswith((b"bplist00", b"%PDF-")) or b"\x00" in raw[:1024]:
        raise ValueError("expected HTML up to 2 MiB")
    parser = SnapshotPage()
    try:
        try:
            html = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            if not CHINESE_ENCODING.search(raw[:8192]):
                raise
            html = raw.decode("gb18030")
        parser.feed(html)
        parser.close()
    except (AssertionError, ValueError, RecursionError):
        raise ValueError("unable to decode or parse snapshot HTML") from None
    text = "".join(parser.parts)
    if not parser.has_html or len(text) > 120000 or "temporarilyoffline" in text.casefold():
        raise ValueError("invalid or unavailable snapshot")
    if address is not None and parser.saved_from is not None and parser.saved_from != address:
        raise ValueError("saved source or timestamp differs from registered replay")
    return text, parser.saved_from
