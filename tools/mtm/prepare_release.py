"""Pinned additions to the original pilot, shared by masking and recovery."""
import hashlib
from pathlib import Path

from .common import loads


DATA = Path(__file__).resolve().with_name('prepare_data')
EXTENSION_SHA256 = 'f5a2ede09eed6ba1b03e7c83892feb66e1320ad99ec4ba15a9f607feb541b25a'
MARKER = 'full-60.sha256'


def extension():
    path = DATA / 'extension.json'
    if path.is_symlink() or not path.is_file():
        raise ValueError('missing or unsafe extension.json')
    raw = path.read_bytes()
    if hashlib.sha256(raw).hexdigest() != EXTENSION_SHA256:
        raise ValueError('extension.json SHA-256 mismatch')
    return loads(raw.decode())


def extend(manifest):
    extra = extension()
    if manifest['tasks'].keys() & extra['tasks'].keys() or manifest['editions'].keys() & extra['editions'].keys():
        raise ValueError('extension overlaps pilot tasks or editions')
    manifest['tasks'].update(extra['tasks'])
    manifest['materials'].extend(extra['materials'])
    manifest['editions'].update(extra['editions'])
    manifest['replays'] = extra['replays']
    return extra['sources']


def is_full(root):
    marker = root / MARKER
    if marker.is_symlink():
        raise ValueError('unsafe full release marker')
    if not marker.exists():
        return False
    if not marker.is_file() or marker.read_bytes() != (EXTENSION_SHA256 + '\n').encode():
        raise ValueError('full release version mismatch')
    return True
