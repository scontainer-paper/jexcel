"""Scalar and delimiter-list input; complex structures never require cell JSON."""

import csv
import io
import math
import re

NUMBER = re.compile(r"-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?\Z")


def scalar(value, kind):
    if kind == "string":
        if not isinstance(value, str):
            raise ValueError("Enter text in this field. Numeric and Boolean cells have different types.")
        return value
    if kind == "boolean":
        if isinstance(value, bool):
            return value
        if isinstance(value, str) and value.lower() in ("true", "false"):
            return value.lower() == "true"
        raise ValueError("Enter TRUE or FALSE.")
    if isinstance(value, bool):
        raise ValueError("Enter a number, not TRUE or FALSE.")
    if isinstance(value, str):
        value = value.strip()
        if not NUMBER.fullmatch(value):
            raise ValueError("Enter a number without a unit or other text.")
        value = float(value) if any(c in value for c in ".eE") else int(value)
    if not isinstance(value, (int, float)) or (isinstance(value, float) and not math.isfinite(value)):
        raise ValueError("Enter a finite number.")
    return value


def sequence(value):
    value = scalar(value, "number")
    if value != int(value) or value < 1:
        raise ValueError("Enter a positive whole-number sequence starting at 1.")
    return int(value)


def encode_list(values, separator):
    tokens = []
    for value in values:
        if value is None:
            tokens.append("null")
            continue
        text = "true" if value is True else "false" if value is False else str(value)
        if text in ("", "null") or any(c in text for c in (separator, '"', '\r', '\n')):
            text = '"' + text.replace('"', '""') + '"'
        tokens.append(text)
    return separator.join(tokens)


def decode_list(value, kind, separator, *, null_tokens=True):
    if not isinstance(value, str):
        return [scalar(value, kind)]
    if not null_tokens:
        try:
            rows = list(csv.reader(io.StringIO(value, newline=""), delimiter=separator, strict=True))
        except csv.Error as exc:
            raise ValueError(f"Check list quotes: {exc}.") from exc
        if len(rows) != 1 or not rows[0]:
            raise ValueError("Enter one delimited list.")
        return [scalar(item, kind) for item in rows[0]]
    # Retain whether a token was quoted: an empty token is null, but "" is text.
    tokens, pos = [], 0
    while True:
        quoted = pos < len(value) and value[pos] == '"'
        text = ""
        if quoted:
            pos += 1
            while True:
                if pos >= len(value):
                    raise ValueError("Close the quoted list item.")
                char = value[pos]
                pos += 1
                if char == '"':
                    if pos < len(value) and value[pos] == '"':
                        text += '"'
                        pos += 1
                    else:
                        break
                else:
                    text += char
            if pos < len(value) and value[pos] != separator:
                raise ValueError("Place a separator after the quoted list item.")
        else:
            end = value.find(separator, pos)
            end = len(value) if end < 0 else end
            text, pos = value[pos:end], end
            if any(c in text for c in ('"', '\r', '\n')):
                raise ValueError("Quote list items containing quotes or line breaks.")
        tokens.append((text, quoted))
        if pos == len(value):
            break
        pos += 1
    result = []
    for i, (value, quoted) in enumerate(tokens, 1):
        try:
            result.append(None if not quoted and value in ("", "null") else scalar(value, kind))
        except ValueError as exc:
            raise ValueError(f"List item {i}: {exc}") from exc
    return result


def same_json(a, b):
    def kind(x):
        return "number" if type(x) in (int, float) else type(x).__name__

    if kind(a) != kind(b):
        return False
    if isinstance(a, dict):
        return a.keys() == b.keys() and all(same_json(a[k], b[k]) for k in a)
    if isinstance(a, list):
        return len(a) == len(b) and all(same_json(x, y) for x, y in zip(a, b, strict=True))
    return a == b
