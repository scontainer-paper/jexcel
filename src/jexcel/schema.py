"""Compile finite, explicitly structured JSON Schema into a reusable layout tree."""

import json
from copy import deepcopy
from dataclasses import dataclass, field
from hashlib import sha256

from jsonschema import Draft202012Validator
from jsonschema.exceptions import SchemaError as JsonSchemaError

from .errors import SchemaError, pointer

SCALARS = {"string", "number", "integer", "boolean"}
TYPES = SCALARS | {"object", "array", "null"}
UNSUPPORTED = {
    "$ref",
    "$dynamicRef",
    "$recursiveRef",
    "if",
    "then",
    "else",
    "not",
    "patternProperties",
    "unevaluatedProperties",
    "unevaluatedItems",
    "dependentSchemas",
}
ALLOWED = {
    "$schema",
    "$id",
    "$comment",
    "title",
    "description",
    "default",
    "examples",
    "deprecated",
    "readOnly",
    "writeOnly",
    "type",
    "properties",
    "required",
    "additionalProperties",
    "items",
    "prefixItems",
    "oneOf",
    "anyOf",
    "allOf",
    "enum",
    "const",
    "minimum",
    "maximum",
    "exclusiveMinimum",
    "exclusiveMaximum",
    "multipleOf",
    "minLength",
    "maxLength",
    "pattern",
    "format",
    "minItems",
    "maxItems",
    "uniqueItems",
    "minProperties",
    "maxProperties",
    "dependentRequired",
    "contains",
    "minContains",
    "maxContains",
    "propertyNames",
}


def fingerprint(schema):
    # Property order affects the filling layout and is intentionally included.
    return sha256(json.dumps(schema, ensure_ascii=True, separators=(",", ":")).encode()).hexdigest()


def json_kind(value):
    if value is None:
        return "null"
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, str):
        return "string"
    if isinstance(value, (int, float)):
        return "number"
    if isinstance(value, dict):
        return "object"
    if isinstance(value, list):
        return "array"
    raise ValueError(f"Not a JSON value: {type(value).__name__}")


@dataclass
class Node:
    kinds: set[str] = field(default_factory=set)
    properties: dict[str, "Node"] = field(default_factory=dict)
    items: "Node | None" = None
    title: str = ""
    forbidden: bool = False

    def merge(self, other):
        self.forbidden = self.forbidden and other.forbidden
        self.kinds |= other.kinds
        self.title = self.title or other.title
        for key, child in other.properties.items():
            if key in self.properties:
                self.properties[key].merge(child)
            else:
                self.properties[key] = child
        if other.items:
            if self.items:
                self.items.merge(other.items)
            else:
                self.items = other.items

    @property
    def scalar_kinds(self):
        return {"number" if k == "integer" else k for k in self.kinds & SCALARS}


def _check_keywords(schema, path=()):
    if isinstance(schema, bool):
        return
    bad = set(schema) & UNSUPPORTED
    unknown = set(schema) - ALLOWED - UNSUPPORTED
    if bad or unknown:
        raise SchemaError(
            f"Unsupported schema keyword(s) at {pointer(path) or '/'}: " + ", ".join(sorted(bad | unknown))
        )
    if isinstance(schema.get("additionalProperties"), dict):
        raise SchemaError("Only explicitly named object fields are supported.")
    for key in ("properties",):
        for name, child in schema.get(key, {}).items():
            _check_keywords(child, path + (key, name))
    for key in ("oneOf", "anyOf", "allOf", "prefixItems"):
        for i, child in enumerate(schema.get(key, [])):
            _check_keywords(child, path + (key, i))
    for key in ("items", "contains", "propertyNames"):
        if key in schema:
            _check_keywords(schema[key], path + (key,))


def _node(schema, path=()):
    if schema is False:
        return Node(forbidden=True)
    if schema is True:
        raise SchemaError(f"Specify a finite value structure at {pointer(path) or '/'}, instead of true.")
    result = Node(title=schema.get("title", ""))
    types = schema.get("type", [])
    result.kinds.update([types] if isinstance(types, str) else types)
    if "properties" in schema:
        result.kinds.add("object")
    if "items" in schema or "prefixItems" in schema:
        result.kinds.add("array")
    if not result.kinds and ("enum" in schema or "const" in schema):
        vals = schema["enum"] if "enum" in schema else [schema["const"]]
        result.kinds.update(json_kind(v) for v in vals)
    for key, child in schema.get("properties", {}).items():
        result.properties[key] = _node(child, path + (key,))
    if "array" in result.kinds and (
        "items" in schema or "prefixItems" in schema or schema.get("maxItems") == 0
    ):
        result.items = Node(forbidden=True)
        for child in schema.get("prefixItems", []):
            result.items.merge(_node(child, path + (None,)))
        if isinstance(schema.get("items"), dict):
            result.items.merge(_node(schema["items"], path + (None,)))
        elif schema.get("items") is not False and schema.get("maxItems") != 0:
            raise SchemaError(
                f"Array items must have a finite schema at {pointer(path) or '/'}. "
                "For a fixed tuple, set items to false."
            )
    # Layout is the union of mentioned paths. The original validator retains
    # the exact oneOf/anyOf/allOf semantics, including position-specific rules.
    for keyword in ("oneOf", "anyOf", "allOf"):
        for branch in schema.get(keyword, []):
            result.merge(_node(branch, path))
    # A finite enum/const can define an array structure without a separate items
    # schema. Its exact allowed values are still checked by the JSON validator.
    if result.items is None and "array" in result.kinds and ("enum" in schema or "const" in schema):
        result.items = Node(forbidden=True)
        for value in schema.get("enum", [schema.get("const")]):
            if isinstance(value, list):
                for item in value:
                    result.items.merge(_value_node(item))
    return result


def _value_node(value):
    kind = json_kind(value)
    node = Node(kinds={kind})
    if kind == "object":
        node.properties = {key: _value_node(item) for key, item in value.items()}
    if kind == "array":
        node.items = Node(forbidden=True)
        for item in value:
            node.items.merge(_value_node(item))
    return node


def compile_schema(schema):
    schema = deepcopy(schema)
    try:
        Draft202012Validator.check_schema(schema)
    except JsonSchemaError as exc:
        raise SchemaError(exc.message) from exc
    _check_keywords(schema)
    root = _node(schema)

    def check(node, path=()):
        if not node.kinds and not node.properties:
            if node.forbidden:
                return
            raise SchemaError(f"Specify a value type or finite alternatives at {pointer(path) or '/'}.")
        if "array" in node.kinds and node.items is None:
            raise SchemaError(f"Specify the array item structure at {pointer(path) or '/'}.")
        for key, child in node.properties.items():
            check(child, path + (key,))
        if node.items:
            check(node.items, path + (None,))

    check(root)
    return schema, root, Draft202012Validator(schema, format_checker=Draft202012Validator.FORMAT_CHECKER)
