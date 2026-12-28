"""MQM-Core whole-job scoring and frozen source tokenizers."""
from collections import Counter
from copy import deepcopy
import json
import re


PROFILE = "mt-mqm-core-1"
VERSION = "standalone-mqm-1"
PENALTIES = {"Neutral": 0, "Minor": 1, "Major": 5, "Critical": 25}
CORE = {
    "Terminology": ["Inconsistent with terminology resource", "Inconsistent use of terminology", "Wrong term"],
    "Accuracy": ["Mistranslation", "Overtranslation", "Undertranslation", "Addition", "Omission", "Do not translate", "Untranslated"],
    "Linguistic conventions": ["Grammar", "Punctuation", "Spelling", "Unintelligible", "Character encoding", "Textual conventions"],
    "Style": ["Organization style", "Third-party style", "Inconsistent with external reference", "Language register", "Awkward style", "Unidiomatic style", "Inconsistent style"],
    "Locale conventions": ["Number format", "Currency format", "Measurement format", "Time format", "Date format", "Address format", "Telephone format", "Shortcut key"],
    "Audience appropriateness": ["Culture-specific reference", "Offensive"],
    "Design and markup": ["Layout", "Markup tag", "Truncation/text expansion", "Missing text", "Link/cross-reference"],
}
TYPES = frozenset(dimension + "/" + kind for dimension, kinds in CORE.items() for kind in kinds)


def _unique_object(pairs):
    result = dict(pairs)
    if len(result) != len(pairs):
        raise ValueError("Duplicate JSON member")
    return result


def _reject_constant(value):
    raise ValueError("Nonfinite JSON number")


def decode_json(text):
    try:
        result = json.loads(text, object_pairs_hook=_unique_object, parse_constant=_reject_constant)
    except (json.JSONDecodeError, UnicodeError):
        raise ValueError("Invalid JSON encoding or syntax") from None
    if not isinstance(result, dict):
        raise ValueError("JSON must contain an object")
    return result


def _nonempty_string(value):
    return isinstance(value, str) and bool(value.strip())


def prepare_job(job):
    if not isinstance(job, dict):
        raise ValueError("Job must be an object")
    for key in ("source_language", "target_language", "tokenizer"):
        if not _nonempty_string(job.get(key)):
            raise ValueError(f"Job requires a nonempty {key}")
    if not isinstance(job.get("brief", ""), str):
        raise ValueError("Job brief must be a string")
    references = job.get("references", {})
    if not isinstance(references, dict) or any(
        not _nonempty_string(name) or not isinstance(text, str) for name, text in references.items()
    ):
        raise ValueError("References must map nonempty names to text")
    units = job.get("units")
    if not isinstance(units, list) or not units:
        raise ValueError("Job requires a nonempty units array")
    frozen = []
    seen = set()
    for unit in units:
        if not isinstance(unit, dict) or not _nonempty_string(unit.get("id")) or not _nonempty_string(unit.get("source")):
            raise ValueError("Every unit requires a nonempty id and source")
        if unit["id"] in seen:
            raise ValueError("Source-unit IDs must be unique")
        if not isinstance(unit.get("target"), str):
            raise ValueError("Every unit requires target text; use an empty string for missing content")
        if type(unit.get("words")) is not int or unit["words"] < 0:
            raise ValueError("Every unit requires a frozen nonnegative integer source-word count")
        seen.add(unit["id"])
        frozen.append({key: unit[key] for key in ("id", "source", "target", "words")})
    return {
        "source_language": job["source_language"], "target_language": job["target_language"],
        "tokenizer": job["tokenizer"], "brief": job.get("brief", ""),
        "references": dict(references), "units": frozen,
        "source_words": sum(unit["words"] for unit in frozen),
    }


def _validate_annotations(annotations, units):
    seen = set()
    for annotation in annotations:
        if not isinstance(annotation, dict) or any(
            not isinstance(annotation.get(key), str) for key in ("unit_id", "type", "severity")
        ):
            raise ValueError("Invalid MQM annotation")
        if annotation["unit_id"] not in units or annotation["type"] not in TYPES or annotation["severity"] not in PENALTIES:
            raise ValueError("Invalid MQM unit, type or severity")
        if not _nonempty_string(annotation.get("explanation")):
            raise ValueError("MQM annotation requires an evidence-based explanation")
        unit = units[annotation["unit_id"]]
        text = unit["target"]
        quote = annotation.get("target_quote")
        start, end = annotation.get("target_start"), annotation.get("target_end")
        if annotation["type"] == "Accuracy/Omission":
            if quote != "" or start is not None or end is not None:
                raise ValueError("Omission evidence requires an empty target quote and null target offsets")
            text = unit["source"]
            quote = annotation.get("source_quote")
            start, end = annotation.get("source_start"), annotation.get("source_end")
            if not unit["target"].strip() and (start != 0 or end != len(text)):
                raise ValueError("A wholly missing target requires one omission spanning the entire source unit")
        if (not isinstance(quote, str) or not quote or type(start) is not int or type(end) is not int
                or not 0 <= start < end <= len(text) or text[start:end] != quote):
            raise ValueError("MQM evidence quote must match the declared unit and Unicode offsets")
        identity = (annotation["unit_id"], annotation["type"], start, end, quote)
        if identity in seen:
            raise ValueError("Duplicate MQM annotation")
        seen.add(identity)


def score(job, judgment):
    job = prepare_job(job)
    if not isinstance(judgment, dict):
        raise ValueError("Judgment must be an object")
    units = {unit["id"]: unit for unit in job["units"]}
    assessable = judgment.get("assessable")
    assessed = judgment.get("assessed_units")
    annotations = judgment.get("annotations")
    reason = judgment.get("unavailable_reason")
    if (type(assessable) is not bool or not isinstance(assessed, list)
            or any(not isinstance(unit_id, str) for unit_id in assessed) or not isinstance(annotations, list)):
        raise ValueError("Invalid assessment coverage")
    missing = sorted(unit["id"] for unit in units.values() if not unit["target"].strip())
    if assessable:
        if len(assessed) != len(units) or set(assessed) != set(units):
            raise ValueError("Whole-job assessment must cover every source unit exactly once")
        if reason is not None:
            raise ValueError("Assessable judgment must have a null unavailable_reason")
        if len(missing) == len(units):
            raise ValueError("No translated content is available for assessment")
    elif assessed or annotations or not _nonempty_string(reason):
        raise ValueError("Unavailable assessment requires a reason and no assessed units or annotations")
    _validate_annotations(annotations, units)
    omitted = sorted({item["unit_id"] for item in annotations if item["type"] == "Accuracy/Omission"})
    if assessable and not set(missing).issubset(omitted):
        raise ValueError("Each missing target unit requires its own omission annotation")
    words = job["source_words"] if assessable else 0
    penalty = sum(PENALTIES[item["severity"]] for item in annotations) if assessable else None
    if assessable and not words:
        reason = "Evaluated source-word count is zero"
    mqm = {
        "profile": PROFILE, "tokenizer": job["tokenizer"], "scope": "whole_job",
        "P": penalty, "W": words,
        "Q": 100 * (1 - penalty / words) if words else None,
        "NPT": 1000 * penalty / words if words else None,
        "reason": reason,
        "severity_counts": dict(Counter(item["severity"] for item in annotations)),
        "type_counts": dict(Counter(item["type"] for item in annotations)),
        "dimension_counts": dict(Counter(item["type"].split("/")[0] for item in annotations)),
        "assessed_units": len(assessed), "total_units": len(units),
        "source_coverage": len(assessed) / len(units),
        "omitted_units": omitted, "missing_target_units": missing,
        "untranslated_units": sorted({item["unit_id"] for item in annotations if item["type"] == "Accuracy/Untranslated"}),
    }
    return {
        "evaluator_version": VERSION, "status": "scored" if words else "unavailable",
        "job": job, "judgment": deepcopy(judgment), "mqm": mqm,
    }


TOKENIZERS = {
    "en-words-v1": re.compile(r"[A-Za-z0-9]+(?:[-'.][A-Za-z0-9]+)*"),
    "zh-han-v1": re.compile(r"[㐀-䶿一-鿿豈-﫿]|[A-Za-z0-9]+(?:[.,:/-][A-Za-z0-9]+)*"),
}
LANGUAGE_TOKENIZERS = {"en": "en-words-v1", "zh-CN": "zh-han-v1"}
CHUNK_WORDS = 12000


def count_words(text, tokenizer):
    return len(TOKENIZERS[tokenizer].findall(text))


def build_job(units, *, source_language, target_language, tokenizer, brief="", references=None):
    """Freeze aligned units into an MQM job, counting source tokens with the declared tokenizer."""
    return prepare_job({
        "source_language": source_language, "target_language": target_language, "tokenizer": tokenizer,
        "brief": brief, "references": references or {},
        "units": [{**unit, "words": count_words(unit["source"], tokenizer)} for unit in units],
    })


def chunks(job, limit=CHUNK_WORDS):
    """Split a job's units into consecutive groups of at most `limit` source tokens (a larger unit stands alone)."""
    groups, current, size = [], [], 0
    for unit in job["units"]:
        if current and size + unit["words"] > limit:
            groups.append(current)
            current, size = [], 0
        current.append(unit)
        size += unit["words"]
    if current:
        groups.append(current)
    return [{**job, "units": group, "source_words": sum(unit["words"] for unit in group)} for group in groups]


def merge_judgments(judgments):
    """Combine per-chunk judgments into one whole-job judgment; any unassessable chunk makes the job unassessable."""
    unavailable = [item.get("unavailable_reason") for item in judgments if item.get("assessable") is not True]
    if unavailable:
        if not all(item.get("assessable") is False for item in judgments):
            raise ValueError("Mixed assessable and unassessable MQM chunks")
        return {"assessable": False, "unavailable_reason": "; ".join(sorted({str(reason) for reason in unavailable})),
                "assessed_units": [], "annotations": []}
    return {
        "assessable": True, "unavailable_reason": None,
        "assessed_units": [unit for item in judgments for unit in item.get("assessed_units", [])],
        "annotations": [annotation for item in judgments for annotation in item.get("annotations", [])],
    }
