"""Generate validated, representable examples from finite JSON Schema.

Generation runs in a bounded subprocess. Draft-7 generation proposals are
always checked against the unchanged Draft 2020-12 schema and Excel round trip.
"""

import json
import random
import subprocess
import sys
import tempfile
from copy import deepcopy
from pathlib import Path

from hypothesis import HealthCheck, Phase, find, settings
from hypothesis import strategies as st
from hypothesis.errors import InvalidArgument, NoSuchExample, Unsatisfiable
from hypothesis_jsonschema import from_schema

from . import ExcelHandler, Options, WorkbookError
from .codec import same_json
from .engine import ILLEGAL_TEXT

SCHEMA_LISTS = ("oneOf", "anyOf", "allOf", "prefixItems")
FORMATS = {
    "date": "2026-01-15", "time": "10:30:00Z", "date-time": "2026-01-15T10:30:00Z",
    "duration": "P2D", "email": "user@example.org", "idn-email": "user@example.org",
    "hostname": "example.org", "idn-hostname": "example.org", "ipv4": "192.0.2.1",
    "ipv6": "2001:db8::1", "uri": "https://example.org/data", "uri-reference": "/data/1",
    "iri": "https://example.org/data", "iri-reference": "/data/1",
    "uuid": "123e4567-e89b-12d3-a456-426614174000", "uri-template": "https://example.org/{id}",
    "json-pointer": "/records/0", "relative-json-pointer": "0/name", "regex": "^[A-Z]+$",
}


def _preferred(schema, variant=0, depth=0):
    """Try populated examples first; the original schema is the fallback."""
    if not isinstance(schema, dict):
        return schema
    result = deepcopy(schema)
    if "enum" in result or "const" in result:
        return result
    for key in SCHEMA_LISTS:
        if key in result:
            result[key] = [_preferred(s, variant + i, depth + 1) for i, s in enumerate(result[key])]
    for key in ("oneOf", "anyOf"):
        if result.get(key):
            # Exercise different alternatives across records and item positions.
            chosen = result[key][variant % len(result[key])]
            result.setdefault("allOf", []).append(deepcopy(chosen))
            break
    if "properties" in result:
        result["properties"] = {k: _preferred(s, variant, depth + 1) for k, s in result["properties"].items()}
        required = list(result.get("required", []))
        maximum = result.get("maxProperties", len(result["properties"]))
        for key in result["properties"]:
            if key not in required and len(required) < maximum and result["properties"][key] is not False:
                required.append(key)
        result["required"] = required
    if isinstance(result.get("items"), dict):
        result["items"] = _preferred(result["items"], variant, depth + 1)
    if result.get("type") == "array" or "items" in result or "prefixItems" in result:
        item = schema.get("items", {})
        alternatives = item.get("oneOf", item.get("anyOf", [])) if isinstance(item, dict) else []
        target = max(2 if depth < 8 else 1, len(alternatives), len(result.get("prefixItems", [])),
                     result.get("minContains", 1) if "contains" in result else 0)
        count = max(result.get("minItems", 0), min(target, result.get("maxItems", target)))
        if result.get("items") is False:
            count = min(count, len(result.get("prefixItems", [])))
        result["minItems"] = count
        result["maxItems"] = min(result.get("maxItems", max(count, 4)), max(count, 4))
        if alternatives and "prefixItems" not in result:
            # An array example can contain a number, a string and an object in
            # separate rows, rather than illustrating only one permitted branch.
            result["prefixItems"] = [
                {"allOf": [deepcopy(item), _preferred(alternatives[(variant + i) % len(alternatives)], variant + i, depth + 1)]}
                for i in range(count)
            ]
            result["items"] = deepcopy(item)
        if "contains" in result:
            wanted = result.get("minContains", 1)
            if wanted <= result.get("maxItems", wanted):
                prefix = result.setdefault("prefixItems", [])
                while len(prefix) < wanted:
                    prefix.append(deepcopy(result.get("items", {})))
                for i in range(wanted):
                    prefix[i] = {"allOf": [prefix[i], deepcopy(result["contains"])]}
                result["minItems"] = max(result["minItems"], wanted)
    return result


def _draft7(schema):
    """Translate tuple syntax; cardinalities are verified by the final validator."""
    if not isinstance(schema, dict):
        return schema
    result = deepcopy(schema)
    result.pop("$schema", None)
    for key in ("properties",):
        if key in result:
            result[key] = {name: _draft7(child) for name, child in result[key].items()}
    for key in SCHEMA_LISTS:
        if key in result:
            result[key] = [_draft7(child) for child in result[key]]
    for key in ("items", "contains", "propertyNames"):
        if key in result:
            result[key] = _draft7(result[key])
    if "prefixItems" in result:
        tail = result.pop("items", True)
        result["items"] = result.pop("prefixItems")
        if result["items"]:
            result["additionalItems"] = tail
        else:
            result["items"] = tail
    if result.pop("minContains", 1) == 0:
        result.pop("contains", None)
    result.pop("maxContains", None)
    return result


def _small_value(value):
    count = 0
    stack = [value]
    while stack:
        item = stack.pop()
        count += 1
        if count > 10_000:
            return False
        if isinstance(item, str) and (len(item) > 32767 or ILLEGAL_TEXT.search(item)):
            return False
        if isinstance(item, dict):
            stack.extend(item.values())
        if isinstance(item, list):
            stack.extend(item)
    return True


def _field_schemas(schema, path):
    if not isinstance(schema, dict):
        return []
    result = [] if path else [schema]
    if path:
        step, *tail = path
        if isinstance(step, str):
            result += _field_schemas(schema.get("properties", {}).get(step), tail)
        else:
            prefix = schema.get("prefixItems", [])
            result += _field_schemas(prefix[step] if step < len(prefix) else schema.get("items"), tail)
    for key in ("oneOf", "anyOf", "allOf"):
        for branch in schema.get(key, []):
            result += _field_schemas(branch, path)
    return result


def _polish(value, validator, variant):
    """Replace arbitrary unconstrained leaves only when the whole record stays valid."""
    box = [deepcopy(value)]

    def walk(parent, key, path):
        current = parent[key]
        if isinstance(current, dict):
            for name in current:
                walk(current, name, path + (name,))
        elif isinstance(current, list):
            for index in range(len(current)):
                walk(current, index, path + (index,))
        elif isinstance(current, str):
            name = next((str(p).replace("_", " ") for p in reversed(path) if isinstance(p, str)), "value")
            offset = variant + 1 + sum(p for p in path if isinstance(p, int))
            formats = [FORMATS[s["format"]] for s in _field_schemas(validator.schema, path)
                       if s.get("format") in FORMATS]
            candidates = [*formats, f"{name} {offset}", f"Example {offset}", str(offset)]
            for candidate in candidates:
                parent[key] = candidate
                if validator.is_valid(box[0]):
                    return
            parent[key] = current
        elif type(current) in (int, float):
            offset = variant + 1 + sum(p for p in path if isinstance(p, int))
            for candidate in (offset, offset * 10, 0, 1, -1):
                parent[key] = candidate
                if validator.is_valid(box[0]):
                    return
            parent[key] = current

    walk(box, 0, ())
    return box[0]


def generate_records(schema, count=3, *, state=True, seed=0):
    """Worker implementation; the HTTP caller uses generate_examples for timeout isolation."""
    handler = ExcelHandler(schema, Options(state=state))
    records = {}
    config = settings(max_examples=150, deadline=None, database=None,
                      phases=[Phase.generate], suppress_health_check=list(HealthCheck))
    for variant in range(count):
        def acceptable(value):
            try:
                return (_small_value(value) and handler.validator.is_valid(value)
                        and same_json(handler.normalized({"r": value}), {"r": value}))
            except (ValueError, KeyError, TypeError):
                return False

        candidate = None
        found = False
        # Explicit schema examples/defaults are preferable to invented content,
        # but are not automatically valid and must pass the same checks.
        hints = schema.get("examples", []) + ([schema["default"]] if "default" in schema else [])
        for hint in hints[variant % max(1, len(hints)):] + hints[:variant % max(1, len(hints))]:
            if acceptable(hint):
                candidate, found = deepcopy(hint), True
                break
        if not found:
            for proposal in (_preferred(schema, variant), schema):
                try:
                    custom_formats = {
                        "uuid": st.uuids().map(str),
                        "duration": st.one_of(st.integers(0, 365).map(lambda n: f"P{n}D"),
                                              st.integers(0, 86400).map(lambda n: f"PT{n}S")),
                    }
                    strategy = from_schema(_draft7(proposal), allow_x00=False, custom_formats=custom_formats)
                    candidate = find(strategy, acceptable, settings=config,
                                     random=random.Random(seed + variant))
                    candidate, found = _polish(candidate, handler.validator, variant), True
                    break
                except (NoSuchExample, Unsatisfiable, InvalidArgument):
                    continue
        if not found:
            suffix = " Enable Preserve empty values and null if the schema requires empty or null values." if not state else ""
            raise ValueError("No valid example was found for this schema. Check for conflicting constraints."
                             + suffix)
        records[f"example-{variant + 1:03d}"] = candidate
    # Validate the actual generated Excel, not just the intermediate JSON.
    with tempfile.TemporaryDirectory() as directory:
        path = Path(directory) / "examples.xlsx"
        try:
            handler.export(records, path)
            restored = handler.read(path)
        except WorkbookError as exc:
            raise ValueError("Example data cannot be represented with these filling options: " + str(exc)) from exc
        if not same_json(records, restored):
            raise ValueError("Example workbook failed its JSON round-trip check.")
    return records


def generate_examples(schema, count=3, *, state=True, seed=0, timeout=20):
    if type(count) is not int or not 1 <= count <= 20:
        raise ValueError("Generate between 1 and 20 example records.")
    payload = json.dumps({"schema": schema, "count": count, "state": state, "seed": seed})
    try:
        process = subprocess.run([sys.executable, "-m", "jexcel.examples"], input=payload,
                                 capture_output=True, text=True, timeout=timeout, check=False)
    except subprocess.TimeoutExpired as exc:
        raise ValueError("Example generation reached its time limit. Reduce the record count or simplify conflicting constraints.") from exc
    try:
        result = json.loads(process.stdout)
    except ValueError as exc:
        raise ValueError("Example generation failed. Check the schema's constraints.") from exc
    if "error" in result:
        raise ValueError(result["error"])
    return result["records"]


if __name__ == "__main__":
    try:
        result = {"records": generate_records(**json.load(sys.stdin))}
    except Exception as exc:
        result = {"error": str(exc)}
    print(json.dumps(result, ensure_ascii=True, allow_nan=False))
