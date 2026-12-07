"""Normalize the web application's finite, static JSON Schema profile."""

from copy import deepcopy

from ..errors import SchemaError, pointer
from ..schema import ALLOWED

FILTERED = {
    "$ref", "$dynamicRef", "$recursiveRef", "$anchor", "$dynamicAnchor",
    "$recursiveAnchor", "$defs", "definitions", "if", "then", "else", "not",
    "dependentSchemas", "dependentRequired", "dependencies", "patternProperties",
    "unevaluatedProperties", "unevaluatedItems", "$vocabulary", "additionalItems",
}
FORMATS = {
    "date-time", "date", "time", "duration", "email", "idn-email", "hostname",
    "idn-hostname", "ipv4", "ipv6", "uri", "uri-reference", "iri", "iri-reference",
    "uuid", "uri-template", "json-pointer", "relative-json-pointer", "regex",
}


def normalize_schema(schema):
    changes = []

    def note(path, action, reason):
        changes.append({"path": pointer(path) or "/", "action": action, "reason": reason})

    def walk(value, path=(), depth=0):
        if depth > 40:
            raise SchemaError("Schema nesting exceeds 40 levels.")
        if isinstance(value, bool):
            return value
        if not isinstance(value, dict):
            raise SchemaError(f"Expected a schema object at {pointer(path) or '/' }.")
        result = {}
        for key, child in value.items():
            p = path + (key,)
            if key in FILTERED or key not in ALLOWED:
                note(p, "removed", "Unsupported keyword; only finite structures and static value rules are used.")
                continue
            if key == "$schema":
                result[key] = "https://json-schema.org/draft/2020-12/schema"
                if child != result[key]:
                    note(p, "changed", "This application uses JSON Schema Draft 2020-12.")
            elif key == "additionalProperties":
                result[key] = False
                if child is not False:
                    note(p, "changed", "Only explicitly declared fields are accepted.")
            elif key == "properties" and isinstance(child, dict):
                result[key] = {name: walk(sub, p + (name,), depth + 1) for name, sub in child.items()}
            elif key in {"oneOf", "anyOf", "allOf", "prefixItems"} and isinstance(child, list):
                result[key] = [walk(sub, p + (i,), depth + 1) for i, sub in enumerate(child)]
            elif key in {"items", "contains", "propertyNames"}:
                if key == "items" and isinstance(child, list):
                    # Preserve the meaning of older tuple schemas when moving to 2020-12.
                    result["prefixItems"] = [walk(sub, p + (i,), depth + 1) for i, sub in enumerate(child)]
                    result["items"] = walk(value.get("additionalItems", False), path + ("items",), depth + 1)
                    note(p, "changed", "Tuple items converted to prefixItems.")
                else:
                    result[key] = walk(child, p, depth + 1)
            else:
                # enum/const/default/examples are DATA, not schemas. Do not filter their keys.
                result[key] = deepcopy(child)
        types = result.get("type", [])
        if "properties" in result or types == "object" or isinstance(types, list) and "object" in types:
            result["additionalProperties"] = False
        if "format" in result and (not isinstance(result["format"], str) or result["format"] not in FORMATS):
            raise SchemaError(f"Unknown format {result['format']!r} at {pointer(path) or '/' }.")
        return result

    return walk(schema), changes
