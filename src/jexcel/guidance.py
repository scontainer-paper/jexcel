"""Schema-derived filling hints shared by Excel and the worksheet editor."""

import json

from jsonschema import Draft202012Validator

from .schema import json_kind


def _combine(keyword, schemas):
    neutral = keyword == "allOf"
    kept = []
    for schema in schemas:
        if schema is (not neutral):
            return not neutral
        if schema is neutral or schema == {}:
            if not neutral and schema == {}:
                return True
            continue
        if schema not in kept:
            kept.append(schema)
    return {keyword: kept} if len(kept) > 1 else kept[0] if kept else neutral


def _at(schema, path):
    """Project possible field values, preserving AND/OR for presentation.

    Alternatives become OR: exclusive branches can differ at other fields.
    Tuple positions share columns, so their hints cover all positions.
    Canonical validation still uses the complete, unchanged schema.
    """
    if not path or isinstance(schema, bool):
        return schema
    step, *tail = path
    types = schema.get("type", [])
    types = [types] if isinstance(types, str) else types
    if types and ("array" if step is None else "object") not in types:
        return False
    if step is None:
        items = list(schema.get("prefixItems", []))
        items.append(schema.get("items", True))
        direct = _combine("anyOf", [_at(s, tail) for s in items])
    else:
        child = schema.get("properties", {}).get(step, schema.get("additionalProperties", True))
        direct = _at(child, tail)
    parts = [direct]
    for keyword in ("allOf", "anyOf", "oneOf"):
        if keyword in schema:
            parts.append(_combine("allOf" if keyword == "allOf" else "anyOf",
                                  [_at(s, path) for s in schema[keyword]]))
    return _combine("allOf", parts)


def _required(schema, key):
    if isinstance(schema, bool):
        return 0
    result = 2 if key in schema.get("required", []) else 0
    for sub in schema.get("allOf", []):
        result = max(result, _required(sub, key))
    for keyword in ("anyOf", "oneOf"):
        statuses = [_required(s, key) for s in schema.get(keyword, []) if s is not False]
        if statuses:
            result = max(result, 2 if all(s == 2 for s in statuses) else int(any(statuses)))
    return result


def _literal(value):
    return value if isinstance(value, str) else json.dumps(value, ensure_ascii=False)


def _finite_choices(schema):
    if schema is False:
        return []
    if schema is True:
        return None
    candidates = schema.get("enum", [schema["const"]] if "const" in schema else None)
    for branch in schema.get("allOf", []):
        values = _finite_choices(branch)
        if values is not None:
            candidates = values if candidates is None else candidates
    for keyword in ("anyOf", "oneOf"):
        if keyword not in schema:
            continue
        branches = [_finite_choices(s) for s in schema[keyword]]
        if all(v is not None for v in branches):
            candidates = [v for values in branches for v in values] if candidates is None else candidates
    if candidates is None:
        return None
    validator = Draft202012Validator(schema, format_checker=Draft202012Validator.FORMAT_CHECKER)
    unique = {}
    for value in candidates:
        if validator.is_valid(value):
            unique[json.dumps(value, sort_keys=True)] = value
    return list(unique.values())


def _count_rule(schema, lo, hi, unit):
    a, b = schema.get(lo), schema.get(hi)
    def label(count):
        return unit[:-1] if count == 1 and unit.endswith("s") else unit
    if a is not None and b is not None:
        return f"{a} {label(a)}" if a == b else f"{a}–{b} {unit}"
    if a is not None:
        return f"At least {a} {label(a)}"
    if b is not None:
        return f"At most {b} {label(b)}"
    return ""


def _choice_rule(vals):
    if not vals:
        return "No permitted values"
    if all(json_kind(v) not in {"object", "array"} for v in vals):
        text = " / ".join(_literal(v) for v in vals)
        return f"Choose: {text}" if len(text) <= 45 else f"{len(vals)} choices"
    return f"{len(vals)} permitted combinations"


def _rules(schema, include_choices=True):
    if isinstance(schema, bool):
        return []
    rules = []
    if schema.get("type") == "integer":
        rules.append("Whole number")
    if "minimum" in schema and "maximum" in schema:
        rules.append(f"{schema['minimum']} ≤ value ≤ {schema['maximum']}")
    else:
        for key, sign in (("minimum", "≥"), ("maximum", "≤")):
            if key in schema:
                rules.append(f"{sign} {schema[key]}")
    for key, sign in (("exclusiveMinimum", ">"), ("exclusiveMaximum", "<")):
        if key in schema:
            rules.append(f"{sign} {schema[key]}")
    if "multipleOf" in schema:
        rules.append(f"Multiples of {schema['multipleOf']}")
    for lo, hi, unit in (("minLength", "maxLength", "characters"),
                         ("minItems", "maxItems", "items"),
                         ("minProperties", "maxProperties", "fields")):
        if rule := _count_rule(schema, lo, hi, unit):
            rules.append(rule)
    if schema.get("uniqueItems"):
        rules.append("Unique items")
    if "format" in schema:
        rules.append({"date": "Date: YYYY-MM-DD", "time": "Time: HH:MM:SS",
                      "date-time": "Date and time (ISO 8601)"}.get(schema["format"], schema["format"]))
    if "pattern" in schema:
        rules.append(f"Pattern: {schema['pattern']}")
    if include_choices and "const" in schema:
        rules.append(f"Value: {_literal(schema['const'])}")
    elif include_choices and "enum" in schema:
        rules.append(_choice_rule(schema["enum"]))
    if "contains" in schema:
        bounds = {"minContains": schema.get("minContains", 1)}
        if "maxContains" in schema:
            bounds["maxContains"] = schema["maxContains"]
        detail = "; ".join(_rules(schema["contains"])) or "the item rule"
        rules.append(_count_rule(bounds, "minContains", "maxContains", "items") + f" matching {detail}")
    if "propertyNames" in schema:
        rules.append("Field names: " + "; ".join(_rules(schema["propertyNames"])))
    for child in schema.get("allOf", []):
        rules.extend(_rules(child, include_choices))
    for keyword in ("anyOf", "oneOf"):
        if keyword in schema:
            texts = ["; ".join(_rules(s, include_choices)) for s in schema[keyword] if s is not False]
            # An unconstrained alternative must not acquire another branch's rules.
            if texts and all(texts):
                texts = list(dict.fromkeys(texts))
                rules.append(" or ".join(f"({s})" for s in texts) if len(texts) > 1 else texts[0])
            elif any(texts):
                rules.append("Rules vary by entry type")
    return list(dict.fromkeys(rules))


class Guidance:
    def __init__(self, schema):
        self.schema = schema
        self.cache = {}

    def at(self, path):
        if path not in self.cache:
            schema = _at(self.schema, path)
            status = _required(_at(self.schema, path[:-1]), path[-1]) if path and path[-1] is not None else 0
            choices = _finite_choices(schema)
            rules = _rules(schema, include_choices=choices is None)
            if choices is not None:
                rules.append(_choice_rule(choices))
            if status == 1:
                rules.insert(0, "Required when applicable")
            self.cache[path] = {"required": status == 2, "rules": rules,
                                "description": schema.get("description", "") if isinstance(schema, dict) else "",
                                "choices": choices}
        return self.cache[path]

    def decorate(self, layout):
        for sheet in layout.sheets:
            for col in sheet.columns:
                if col.kind in {"record", "index"}:
                    continue
                for depth in range(len(col.heading) - 1):
                    path = col.path[:len(sheet.path) + depth + 1]
                    guide = self.at(path)
                    col.heading_hints.append({k: guide[k] for k in ("required", "rules", "description")})
                if col.kind in {"number", "string", "boolean"}:
                    choices = self.at(col.path)["choices"]
                    if choices is not None:
                        col.choices = [_literal(v) for v in choices if json_kind(v) == col.kind]
                if col.kind == "boolean" and col.choices is None:
                    col.choices = ["true", "false"]


def header_hint(sheet, row, col):
    hints = sheet.columns[col].heading_hints
    return hints[row] if row < len(hints) else {}


def header_text(label, hint):
    return label + (" *" if hint.get("required") else "") + (
        "\n" + "\n".join(hint["rules"]) if hint.get("rules") else "")
