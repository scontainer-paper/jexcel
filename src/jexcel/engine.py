"""Compile once, append rows on export, index rows once on import."""

import json
import math
import os
import re
import tempfile
from collections import defaultdict
from contextlib import contextmanager
from copy import deepcopy
from dataclasses import asdict, dataclass, field
from pathlib import Path

import openpyxl
import xlsxwriter
from openpyxl.utils import get_column_letter

from .codec import decode_list, encode_list, scalar, sequence
from .errors import Issue, Location, WorkbookError, pointer
from .guidance import Guidance, header_hint, header_text
from .layout import Layout, Options
from .schema import compile_schema, fingerprint, json_kind
from .workbook import finalize_header_merges

MISSING = object()
STATES = {"emptyObj": {}, "emptyArr": [], "null": None, "emptyString": ""}
META = "_jexcel"
VERSION = 2
ILLEGAL_TEXT = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def actual_path(schema_path, indices):
    it = iter(indices)
    return tuple(next(it) if p is None else p for p in schema_path)


def abstract_path(path):
    return tuple(None if isinstance(p, int) else p for p in path)


@contextmanager
def atomic_path(destination):
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(suffix=destination.suffix, dir=destination.parent)
    os.close(fd)
    try:
        yield temporary
        os.replace(temporary, destination)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


@dataclass
class Branch:
    children: dict = field(default_factory=dict)
    value: object = MISSING
    locations: list = field(default_factory=list)


class ExcelHandler:
    """Standalone successor to the schema-driven parts of the MGE ExcelHandler.

    Records are a mapping from nonempty string record IDs to JSON values.
    All public write operations are atomic. Validation never calls a network service.
    """

    def __init__(self, schema, options=None, *, format_version=VERSION):
        self.options = options or Options()
        self.format_version = format_version
        self.schema, self.root, self.validator = compile_schema(schema)
        self.layout = Layout(self.root, self.options, inline_nulls=format_version >= 2)
        self.guidance = Guidance(self.schema)
        self.guidance.decorate(self.layout)
        self.schema_hash = fingerprint(self.schema)

    def template(self, path, *, entry_rows=20):
        return self._write(path, {}, entry_rows=entry_rows)

    def export(self, records, path):
        return self._write(path, records, entry_rows=0)

    def normalized(self, records):
        """Expected simplified data; array elements are never silently removed."""
        if self.options.state:
            return records

        def normalize(value, node, path, field_value=False):
            if field_value and (value is None or value == {} or value == [] or value == ""):
                return MISSING
            if isinstance(value, dict):
                out = {}
                for key, val in value.items():
                    if key not in node.properties:
                        raise WorkbookError(
                            [
                                Issue(
                                    "undefined_field",
                                    f"Field {pointer(path + (key,))} is not defined.",
                                    "Add the field to the schema before exporting it.",
                                )
                            ]
                        )
                    v = normalize(val, node.properties[key], path + (key,), True)
                    if v is not MISSING:
                        out[key] = v
                return MISSING if field_value and not out else out
            if isinstance(value, list):
                # Quoted delimiter-list tokens can preserve empty strings.
                if self.layout.inline_kind(node):
                    return value
                return [normalize(v, node.items, path + (i,)) for i, v in enumerate(value)]
            return value

        return {key: normalize(value, self.root, ()) for key, value in records.items()}

    def _validation_issues(self, record, value, locate=None, implicit_nulls=None):
        issues = []
        required_seen = set()
        for error in self.validator.iter_errors(value):
            path = tuple(error.absolute_path)
            paths = [path]
            if error.validator == "required" and isinstance(error.instance, dict):
                paths = [path + (key,) for key in error.validator_value if key not in error.instance]
            for p in paths:
                if error.instance is None and implicit_nulls and (record, p) in implicit_nulls:
                    issues.append(Issue(
                        "schema_null",
                        f"Array position {p[-1] + 1} is null because its index is missing; the schema rejects null here.",
                        "Fill that position, correct the index, or allow null in the item schema.",
                        record, pointer(p), implicit_nulls[(record, p)],
                    ))
                    continue
                if error.validator == "required":
                    if p in required_seen:
                        continue
                    required_seen.add(p)
                suggestion = {
                    "required": "Fill the required field, or restore its missing parent entry.",
                    "type": "Use the value type specified by this field.",
                    "minimum": f"Enter a value greater than or equal to {error.validator_value}.",
                    "maximum": f"Enter a value less than or equal to {error.validator_value}.",
                    "enum": f"Choose one of {error.validator_value!r}.",
                    "oneOf": "Fill only the applicable alternative and check its required fields.",
                    "anyOf": "Check the filled alternative and its required fields.",
                    "uniqueItems": "Remove or correct the repeated item.",
                }.get(
                    error.validator,
                    f"Correct the value to satisfy {error.validator}={error.validator_value!r}.",
                )
                locations = locate(record, p) if locate else []
                # A branch constraint can involve several filled cells.
                if locate and error.validator in ("oneOf", "anyOf"):
                    locations = locate(record, p, descendants=True)
                issues.append(
                    Issue(
                        "schema_" + str(error.validator),
                        f"Required field {p[-1]!r} is missing."
                        if error.validator == "required"
                        else error.message,
                        suggestion,
                        record,
                        pointer(p),
                        locations,
                    )
                )
        return issues

    @staticmethod
    def _write_value(ws, row, col, value, fmt):
        if isinstance(value, str):
            if len(value) > 32767 or ILLEGAL_TEXT.search(value):
                raise WorkbookError(
                    [
                        Issue(
                            "cell_text",
                            "Text exceeds Excel's cell limits or contains control characters.",
                            "Shorten the value or use a file reference.",
                            locations=[Location(ws.name, f"{get_column_letter(col + 1)}{row + 1}")],
                        )
                    ]
                )
            # Always literal, including values beginning with '=' or URL text.
            ws.write_string(row, col, value, fmt)
        elif isinstance(value, bool):
            ws.write_boolean(row, col, value, fmt)
        elif isinstance(value, (int, float)):
            if isinstance(value, float) and not math.isfinite(value):
                raise ValueError("Non-finite numbers are not JSON values.")
            # Excel's numeric cells have limited precision. Text in a numeric
            # schema column is parsed numerically on import, without type loss.
            if (isinstance(value, int) and abs(value) >= 10**15) or float(format(value, ".16g")) != value:
                ws.write_string(row, col, repr(value), fmt)
            else:
                ws.write_number(row, col, value, fmt)

    def _write(self, path, records, entry_rows):
        if not isinstance(records, dict) or any(not isinstance(k, str) or not k for k in records):
            raise ValueError("Records must map nonempty string IDs to JSON values.")
        if entry_rows < 0 or entry_rows > 100000:
            raise ValueError("entry_rows must be between 0 and 100000.")
        original = records
        records = self.normalized(records)
        counters = {s.name: s.first_data_row - 1 for s in self.layout.sheets}
        with atomic_path(path) as temporary:
            with xlsxwriter.Workbook(
                temporary, {"constant_memory": True, "strings_to_formulas": False, "strings_to_urls": False}
            ) as book:
                textfmt = book.add_format(
                    {
                        "font_name": "Helvetica Neue",
                        "font_size": 10,
                        "valign": "vcenter",
                        "num_format": "@",
                        "text_wrap": True,
                    }
                )
                fmt = book.add_format({"font_name": "Helvetica Neue", "font_size": 10, "valign": "vcenter"})
                head = book.add_format(
                    {
                        "font_name": "Helvetica Neue",
                        "font_size": 10,
                        "bold": True,
                        "align": "center",
                        "valign": "vcenter",
                        "bg_color": "#EDF3F7",
                        "text_wrap": True,
                        "bottom": 1,
                        "bottom_color": "#CCD6DF",
                    }
                )
                linkfmt = book.add_format(
                    {
                        "font_name": "Helvetica Neue",
                        "font_size": 10,
                        "bold": True,
                        "font_color": "#145994",
                        "underline": True,
                        "align": "center",
                        "valign": "vcenter",
                        "bg_color": "#EDF3F7",
                    }
                )
                requiredfmt = book.add_format({"font_color": "#B83239", "bold": True})
                rulefmt = book.add_format({"font_color": "#52675D", "font_size": 9})
                worksheets = {}
                widths = {}
                choice_lists = []
                for sheet in self.layout.sheets:
                    ws = book.add_worksheet(sheet.name)
                    worksheets[sheet.name] = ws
                    ws.hide_gridlines(2)
                    ws.freeze_panes(len(sheet.header), sheet.key_count)
                    ws.set_default_row(18)
                    ws.set_landscape()
                    ws.fit_to_pages(1, 0)
                    ws.repeat_rows(0, len(sheet.header) - 1)
                    for column in sheet.columns:
                        width = min(36, max(14, max(map(len, column.heading)) + 3))
                        if column.kind == "inline":
                            width = 48
                        elif column.kind == "number":
                            width = max(22, width)
                        elif column.kind == "string":
                            width = max(20, width)
                        widths[(sheet.name, column.index)] = width
                        ws.set_column(
                            column.index,
                            column.index,
                            width,
                            textfmt if column.kind in ("string", "record", "state", "inline") else fmt,
                        )
                    for r, values in enumerate(sheet.header):
                        line_count = 0
                        for c, value in enumerate(values):
                            if not value:
                                continue
                            span = next((end for top, left, bottom, end in sheet.merges
                                         if top == r and left == c), c)
                            width = sum(widths[(sheet.name, i)] for i in range(c, span + 1))
                            lines = sum(max(1, math.ceil(len(rule) / max(1, width - 2)))
                                        for rule in header_hint(sheet, r, c).get("rules", []))
                            line_count = max(line_count, lines)
                        ws.set_row(r, 30 + 15 * line_count)
                        for c, value in enumerate(values):
                            if value is None:
                                ws.write_blank(r, c, None, head)
                                continue
                            if r == len(sheet.columns[c].heading) - 1 and sheet.columns[c].kind == "link":
                                target = sheet.columns[c].target
                                quoted_target = target.replace("'", "''")
                                ws.write_url(r, c, f"internal:'{quoted_target}'!A1", linkfmt, "Open entries")
                            else:
                                hint = header_hint(sheet, r, c)
                                parts = [value]
                                if hint.get("required"):
                                    parts += [requiredfmt, " *"]
                                if hint.get("rules"):
                                    parts += [rulefmt, "\n" + "\n".join(hint["rules"])]
                                if len(parts) > 1:
                                    ws.write_rich_string(r, c, *parts, head)
                                else:
                                    ws.write_string(r, c, value, head)
                    # The expected visible header includes each navigation label.
                    first = sheet.first_data_row - 1
                    for col in sheet.columns:
                        source = list(STATES) if col.kind == "state" else col.choices
                        if source:
                            # A hidden range handles commas, long lists and literal text
                            # without Excel's 255-character inline-list limit.
                            name = f"JExcelChoices{len(choice_lists) + 1}"
                            start = sum(len(v) for v in choice_lists) + 1
                            book.define_name(name, f"='_jexcel_choices'!$A${start}:$A${start + len(source) - 1}")
                            choice_lists.append(source)
                            ws.data_validation(
                                first,
                                col.index,
                                1048575,
                                col.index,
                                {
                                    "validate": "list",
                                    "source": f"={name}",
                                    "ignore_blank": True,
                                    "show_error": True,
                                    "error_title": "Check this value",
                                    "error_message": "Choose a listed value.",
                                },
                            )
                    for r in range(first, first + entry_rows):
                        for c in range(len(sheet.columns)):
                            ws.write_blank(r, c, None, fmt)
                meta = book.add_worksheet(META)
                meta.hide()
                payload = json.dumps(
                    {
                        "version": self.format_version,
                        "schema": self.schema,
                        "options": asdict(self.options),
                        "schema_hash": self.schema_hash,
                    },
                    ensure_ascii=True,
                    separators=(",", ":"),
                )
                for r, offset in enumerate(range(0, len(payload), 30000)):
                    meta.write_string(r, 0, payload[offset : offset + 30000])
                if choice_lists:
                    choices_sheet = book.add_worksheet("_jexcel_choices")
                    choices_sheet.hide()
                    choice_row = 0
                    for values in choice_lists:
                        for value in values:
                            choices_sheet.write_string(choice_row, 0, value)
                            choice_row += 1

                def row_write(sheet, record, indices, value):
                    row = counters[sheet.name]
                    counters[sheet.name] += 1
                    if row >= 1048576:
                        raise WorkbookError(
                            [
                                Issue(
                                    "row_limit",
                                    f"{sheet.name} exceeds Excel's row limit.",
                                    "Split the batch into smaller workbooks.",
                                )
                            ]
                        )
                    values = {0: record}
                    for i, v in enumerate(indices[: sheet.key_count - 1]):
                        values[i + 1] = v + 1

                    def put(path, kind, val):
                        column = sheet.col(path, kind)
                        if column is None:
                            raise WorkbookError(
                                [
                                    Issue(
                                        "structure",
                                        f"No {kind} field exists for {pointer(path)}.",
                                        "Check the schema and selected filling options.",
                                        record,
                                    )
                                ]
                            )
                        values[column.index] = val

                    def emit(node, path, val):
                        kind = json_kind(val)
                        allowed = {"number" if k == "integer" else k for k in node.kinds}
                        if kind not in allowed:
                            raise WorkbookError(
                                [
                                    Issue(
                                        "structure",
                                        f"Unexpected {kind} at {pointer(path)}.",
                                        "Use a value structure defined by the schema.",
                                        record,
                                    )
                                ]
                            )
                        if val is None or val == {} or val == [] or val == "":
                            marker = {
                                "null": "null",
                                "object": "emptyObj",
                                "array": "emptyArr",
                                "string": "emptyString",
                            }[kind]
                            if self.options.state:
                                put(path, "state", marker)
                            elif val is None and path == sheet.path and sheet.depth and (
                                allowed - {"null"} not in ({"object"}, {"array"})
                            ):
                                pass  # The keyed blank scalar/mixed item preserves null, including a suffix.
                            elif (
                                path == sheet.path
                                and kind in ("object", "array")
                                and allowed - {"null"} == {kind}
                            ):
                                pass  # An explicit, unambiguous element row preserves this empty container.
                            else:
                                raise WorkbookError(
                                    [
                                        Issue(
                                            "state_required",
                                            f"Cannot distinguish {marker} at {pointer(path)} without state.",
                                            "Enable state to distinguish this empty value from other empty states.",
                                            record,
                                        )
                                    ]
                                )
                        elif kind == "object":
                            for key, child in val.items():
                                if key not in node.properties:
                                    raise WorkbookError(
                                        [
                                            Issue(
                                                "undefined_field",
                                                f"Field {key!r} is not defined.",
                                                "Add the field to the schema.",
                                                record,
                                                pointer(path + (key,)),
                                            )
                                        ]
                                    )
                                emit(node.properties[key], path + (key,), child)
                        elif kind == "array":
                            if self.layout.inline_kind(node):
                                put(path, "inline", encode_list(val, self.options.separator))
                            else:
                                sub = self.layout.by_path[path + (None,)]
                                last_present = next((i for i in range(len(val) - 1, -1, -1) if val[i] is not None), -1)
                                for i, child in enumerate(val):
                                    if child is None and not self.options.state and (
                                        sub.node.kinds - {"null"} in ({"object"}, {"array"})
                                    ):
                                        if i < last_present:
                                            continue  # A later explicit index retains this null position.
                                        raise WorkbookError([Issue(
                                            "state_required",
                                            f"Trailing null at {pointer(path)} has no later index to retain its position.",
                                            "Enable state to preserve the array length and distinguish null from an empty container.",
                                            record,
                                        )])
                                    row_write(sub, record, indices + (i,), child)
                        else:
                            put(path, kind, val)

                    emit(sheet.node, sheet.path, value)
                    ws = worksheets[sheet.name]
                    lines = 1
                    for col, val in values.items():
                        if isinstance(val, str):
                            capacity = max(8, int(widths[(sheet.name, col)] * 0.9))
                            lines = max(
                                lines,
                                sum(max(1, math.ceil(len(part) / capacity)) for part in val.split("\n")),
                            )
                    ws.set_row(row, min(409, 18 * lines))
                    for col, val in sorted(values.items()):
                        self._write_value(ws, row, col, val, textfmt if isinstance(val, str) else fmt)

                for record, value in records.items():
                    issues = self._validation_issues(record, original[record])
                    if not self.options.state and value != original[record]:
                        issues += self._validation_issues(record, value)
                    if issues:
                        raise WorkbookError(issues)
                    row_write(self.layout.root, record, (), value)
            finalize_header_merges(temporary, self.layout.sheets)
        return {
            "records": len(records),
            "sheets": len(self.layout.sheets),
            "rows": {s.name: counters[s.name] - s.first_data_row + 1 for s in self.layout.sheets},
            "bytes": Path(path).stat().st_size,
        }

    @staticmethod
    def _metadata(book):
        metadata_sheet = next((name for name in (META, "_dcexcel") if name in book.sheetnames), None)
        if metadata_sheet is None:
            raise WorkbookError(
                [
                    Issue(
                        "metadata",
                        "Workbook schema information is missing.",
                        "Generate a new filling template and copy the data into it.",
                    )
                ]
            )
        try:
            meta = json.loads(
                "".join(str(row[0]) for row in book[metadata_sheet].iter_rows(values_only=True) if row[0])
            )
            if meta["version"] not in (1, VERSION) or fingerprint(meta["schema"]) != meta["schema_hash"]:
                raise ValueError("Schema fingerprint or format version does not match.")
            return meta
        except (ValueError, KeyError, TypeError) as exc:
            raise WorkbookError(
                [Issue("metadata", str(exc), "Use an unmodified generated template.")]
            ) from exc

    @classmethod
    def from_workbook(cls, path):
        book = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            meta = cls._metadata(book)
            return cls(meta["schema"], Options(**meta["options"]), format_version=meta["version"])
        finally:
            book.close()

    def read(self, path):
        book = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            return self._read(book)
        finally:
            book.close()

    def read_tables(self, tables):
        """Import worksheet data rows, preserving their physical error coordinates.

        Values are literal JSON scalars; headers come from the compiled layout.
        Array order still comes exclusively from explicit keys in full mode.
        """
        from .tables import TableBook

        return self._read(TableBook(self, tables))

    def _read(self, book):
        meta = self._metadata(book)
        if meta["schema_hash"] != self.schema_hash or meta["options"] != asdict(self.options):
            raise WorkbookError(
                [
                    Issue(
                        "schema_mismatch",
                        "Workbook schema or filling options differ from this handler.",
                        "Use ExcelHandler.from_workbook(), or regenerate the workbook.",
                    )
                ]
            )
        issues, trees, origins, row_numbers = [], {}, {}, {}
        implicit_nulls = {}
        parsed_sheets = []
        anchor_rows = []
        invalid_key_records = set()
        duplicate_groups = set()
        conflicts = {}

        def issue(code, message, suggestion, record=None, p=(), locs=()):
            issues.append(Issue(code, message, suggestion, record, pointer(p), list(locs)))

        def add(record, path, value, locations):
            branch = trees.setdefault(record, Branch())
            for depth, step in enumerate(path):
                if branch.value is not MISSING:
                    conflict_path = path[:depth]
                    key = (record, conflict_path)
                    if key not in conflicts:
                        issue(
                            "conflicting_fields",
                            f"A value or state at {pointer(conflict_path) or '/'} conflicts with populated child fields.",
                            "Keep the intended value or child fields, and clear the conflicting entries.",
                            record,
                            conflict_path,
                            branch.locations,
                        )
                        conflicts[key] = issues[-1]
                    finding = conflicts[key]
                    finding.locations = list(dict.fromkeys(finding.locations + locations))
                    return
                branch = branch.children.setdefault(step, Branch())
            if branch.value is not MISSING or branch.children:
                old = branch.locations or [
                    loc
                    for (r, p), locs in origins.items()
                    if r == record and p[: len(path)] == path
                    for loc in locs
                ]
                issue(
                    "conflicting_fields",
                    "More than one value or alternative is filled for the same field.",
                    "Keep only the applicable alternative. A state marker cannot accompany a value or children.",
                    record,
                    path,
                    old + locations,
                )
                conflicts[(record, path)] = issues[-1]
                return
            branch.value = value
            branch.locations = locations
            origins[(record, path)] = locations

        for sheet in self.layout.sheets:
            if sheet.name not in book.sheetnames:
                issue(
                    "missing_sheet",
                    f"Worksheet {sheet.name!r} is missing.",
                    "Restore the worksheet from a new template.",
                )
                continue
            ws = book[sheet.name]
            rows = ws.iter_rows()
            for r, expected in enumerate(sheet.header, 1):
                observed = next(rows, ())
                for c, value in enumerate(expected):
                    if r == len(sheet.columns[c].heading) and sheet.columns[c].kind == "link":
                        value = "Open entries"
                    actual = observed[c].value if c < len(observed) else None
                    decorated = header_text(value, header_hint(sheet, r - 1, c)) if value else value
                    legacy_id = c == 0 and r == 1 and value == "Data ID" and actual == "Record"
                    if actual not in (value, decorated) and not legacy_id:
                        issue(
                            "header",
                            f"Header does not match the generated layout: expected {value!r}.",
                            "Restore the generated headings and column order.",
                            locs=[Location(sheet.name, f"{get_column_letter(c + 1)}{r}")],
                        )
            sheet_rows = []
            for row, cells in enumerate(rows, sheet.first_data_row):
                vals = tuple(c.value for c in cells)
                if all(v is None or v == "" for v in vals):
                    continue

                def loc(c, sheet_name=sheet.name, row_number=row):
                    return Location(sheet_name, f"{get_column_letter(c + 1)}{row_number}")

                if len(vals) < len(sheet.columns):
                    vals += (None,) * (len(sheet.columns) - len(vals))
                if any(v is not None for v in vals[len(sheet.columns) :]):
                    issue(
                        "extra_column",
                        "Data is present outside the generated columns.",
                        "Move each value to its schema-defined column.",
                        locs=[loc(len(sheet.columns))],
                    )
                record = vals[0]
                if not isinstance(record, str) or not record:
                    issue(
                        "record_id",
                        "Every populated row needs a text Data ID.",
                        "Enter the same Data ID used on the Records worksheet.",
                        locs=[loc(0)],
                    )
                    continue
                if any(c.data_type in ("f", "e") for c in cells):
                    bad = [loc(i) for i, c in enumerate(cells) if c.data_type in ("f", "e")]
                    issue(
                        "cell_formula",
                        "Formula or Excel error cells cannot be imported as data.",
                        "Replace the formula or error with its intended literal value.",
                        record,
                        locs=bad,
                    )
                    continue
                indices, invalid = [], False
                for i in range(1, sheet.key_count):
                    try:
                        indices.append(sequence(vals[i]) - 1)
                    except ValueError as exc:
                        label = sheet.columns[i].heading[0]
                        reason = "is missing" if vals[i] is None or vals[i] == "" else f"is invalid: {exc}"
                        issue(
                            "sequence",
                            f"{label} {reason}.",
                            f"Enter a positive integer in {label}.",
                            record,
                            locs=[loc(i)],
                        )
                        invalid = True
                if invalid:
                    invalid_key_records.add((sheet.name, record))
                    continue
                indices = tuple(indices)
                sheet_rows.append(((record, indices), row, vals))

            # Compare integer positions, not their displayed text. Retain the
            # physical row only for diagnostics, never as part of the rowkey.
            sheet_rows.sort(key=lambda item: item[0])
            parsed_sheets.append((sheet, sheet_rows))

        # Index every sheet before resolving references. Neither worksheet tab
        # order nor the order in which sheets are scanned determines ownership.
        def display_key(sheet, record, indices):
            labels = [column.heading[0] for column in sheet.columns[1:sheet.key_count]]
            return ", ".join([f"Data ID={record!r}"] + [
                f"{label}={index + 1}" for label, index in zip(labels, indices, strict=False)
            ])

        for sheet, sheet_rows in parsed_sheets:
            keys = {}
            row_numbers[sheet.name] = keys
            for key, row, _ in sheet_rows:
                record, indices = key

                def loc(c, sheet_name=sheet.name, row_number=row):
                    return Location(sheet_name, f"{get_column_letter(c + 1)}{row_number}")

                if key in keys:
                    duplicate_groups.add((sheet.name, record, indices[:-1]))
                    key_col = sheet.key_count - 1
                    issue(
                        "duplicate_key",
                        f"Two rows have the same key: {display_key(sheet, record, indices)}.",
                        "Use distinct Data IDs or sequence numbers within the same parent group.",
                        record,
                        locs=[
                            Location(sheet.name, f"{get_column_letter(key_col + 1)}{keys[key]}"),
                            loc(key_col),
                        ],
                    )
                    continue
                keys[key] = row

        missing_parents = {}
        for sheet, sheet_rows in parsed_sheets:
            for (record, indices), row, _ in sheet_rows:

                def loc(c, sheet_name=sheet.name, row_number=row):
                    return Location(sheet_name, f"{get_column_letter(c + 1)}{row_number}")

                if sheet.parent:
                    if sheet.parent.name not in book.sheetnames:
                        continue
                    parent_key = (record, indices[:-1])
                    if parent_key not in row_numbers.get(sheet.parent.name, {}):
                        key = (sheet.parent.name, parent_key)
                        locations = [loc(i) for i in range(sheet.key_count - 1)]
                        if key not in missing_parents:
                            issue(
                                "missing_parent",
                                f"No parent row exists on {sheet.parent.name!r} with {display_key(sheet.parent, *parent_key)}.",
                                "Correct the highlighted parent references or add this parent row.",
                                record,
                                actual_path(sheet.parent.path, indices[:-1]),
                            )
                            missing_parents[key] = issues[-1]
                        finding = missing_parents[key]
                        finding.locations = list(dict.fromkeys(finding.locations + locations))

        # Check each array's position set after sorting complete rowkeys. A
        # group's first physical row need not be its first logical element.
        for sheet, _ in parsed_sheets:
            if not sheet.depth or self.layout.allows_null_gaps(sheet):
                continue
            previous_group = None
            expected_index = 0
            reported_gap = False
            for (record, indices), row in row_numbers[sheet.name].items():
                # An unreadable key may be the apparently missing position.
                # Resolve that key before diagnosing dependent position gaps.
                if (sheet.name, record) in invalid_key_records:
                    continue
                group = (record, indices[:-1])
                if group != previous_group:
                    previous_group = group
                    expected_index = 0
                    reported_gap = False
                if (sheet.name, record, indices[:-1]) in duplicate_groups:
                    continue
                if group not in row_numbers.get(sheet.parent.name, {}):
                    continue
                # A child reference has already identified this absent parent
                # row. Keep that actionable finding instead of repeating it as
                # a gap on the parent sheet. Still report other missing positions.
                while expected_index < indices[-1] and (
                    sheet.name, (record, indices[:-1] + (expected_index,))
                ) in missing_parents:
                    expected_index += 1
                if indices[-1] != expected_index and not reported_gap:
                    array_path = actual_path(sheet.array_path, indices[:-1])
                    issue(
                        "sequence_gap",
                        f"Array position {expected_index + 1} at {pointer(array_path)} needs an explicit state or value.",
                        "Add the missing position and specify null, an empty container, or its data.",
                        record,
                        array_path,
                        [Location(sheet.name, f"{get_column_letter(sheet.key_count)}{row}")],
                    )
                    reported_gap = True
                expected_index = indices[-1] + 1

        # Invalid or ambiguous keys cannot be used to reconstruct values.
        # Report them before a first/last encountered row could win a conflict.
        if issues:
            raise WorkbookError(issues)

        for sheet, sheet_rows in parsed_sheets:
            for (record, indices), row, vals in sheet_rows:

                def loc(c, sheet_name=sheet.name, row_number=row):
                    return Location(sheet_name, f"{get_column_letter(c + 1)}{row_number}")

                anchor = actual_path(sheet.path, indices)
                anchor_rows.append((record, anchor, sheet.node, loc(0)))
                trees.setdefault(record, Branch())
                for column in sheet.columns[sheet.key_count :]:
                    raw = vals[column.index]
                    if raw is None or raw == "":
                        continue
                    path = actual_path(column.path, indices)
                    locations = [loc(column.index)]
                    try:
                        if column.kind == "state":
                            if raw not in STATES:
                                raise ValueError("Choose emptyObj, emptyArr, null, or emptyString.")
                            value = deepcopy(STATES[raw])
                            node = sheet.local_nodes[column.path]
                            if json_kind(value) not in node.kinds:
                                raise ValueError(f"State {raw!r} is not allowed by this field's structure.")
                        elif column.kind == "inline":
                            value = decode_list(
                                raw,
                                self.layout.inline_kind(sheet.local_nodes[column.path]),
                                self.options.separator,
                                null_tokens=meta["version"] >= 2,
                            )
                        elif column.kind == "link":
                            raise ValueError(
                                "This column links to an item worksheet; enter the values there."
                            )
                        else:
                            value = scalar(raw, column.kind)
                        add(record, path, value, locations)
                    except (ValueError, TypeError) as exc:
                        issue(
                            "cell_value",
                            str(exc),
                            "Correct this cell using its field type and filling format.",
                            record,
                            path,
                            locations,
                        )

        # A key-only row may have descendants on another worksheet. Resolve it
        # only after all worksheets have been read.
        # Materialize terminal rows before deciding whether their ancestors are empty.
        for record, path, node, location in sorted(anchor_rows, key=lambda anchor: len(anchor[1]), reverse=True):
            if any(rec == record and path[:len(prefix)] == prefix for rec, prefix in conflicts):
                continue
            branch = trees[record]
            exists = True
            for step in path:
                if step not in branch.children:
                    exists = False
                    break
                branch = branch.children[step]
            if exists and (branch.children or branch.value is not MISSING):
                continue
            kinds = node.kinds - {"null"}
            if isinstance(path[-1] if path else None, int) and not kinds & {"object", "array"}:
                add(record, path, None, [location])
            elif not self.options.state and kinds in ({"object"}, {"array"}):
                add(record, path, {} if "object" in kinds else [], [location])
            elif not self.options.state and path and isinstance(path[-1], int):
                add(record, path, None, [location])
            else:
                issue(
                    "empty_entry",
                    "This row has a key but no value, descendants, or state marker.",
                    "Fill an applicable field, specify an empty state, or remove the unused row.",
                    record,
                    path,
                    [location],
                )

        def build(record, branch, path=()):
            if branch.value is not MISSING:
                return branch.value
            steps = branch.children
            if not steps:
                return {}
            if all(isinstance(k, str) for k in steps):
                return {k: build(record, b, path + (k,)) for k, b in steps.items()}
            if all(isinstance(k, int) for k in steps):
                positions = sorted(steps)
                if positions[-1] >= 1048576:
                    issue("array_size", "The largest index exceeds the supported array length of 1048576.",
                          "Correct the array index or split the data.", record, path,
                          locate(record, path, descendants=True))
                    return []
                item_sheet = self.layout.by_path[abstract_path(path) + (None,)]
                if positions != list(range(len(positions))) and not self.layout.allows_null_gaps(item_sheet):
                    issue(
                        "sequence_gap",
                        f"An array position at {pointer(path)} needs an explicit state or value.",
                        "Add the missing position and specify null, an empty container, or its data.",
                        record,
                        path,
                        locate(record, path, descendants=True),
                    )
                prefix = tuple(p for p in path if isinstance(p, int))
                for left, right in zip([-1] + positions[:-1], positions, strict=True):
                    row = row_numbers[item_sheet.name].get((record, prefix + (right,)))
                    locations = [Location(item_sheet.name, f"{get_column_letter(item_sheet.key_count)}{row}")] if row else []
                    for missing in range(left + 1, right):
                        implicit_nulls[(record, path + (missing,))] = locations
                return [build(record, steps[k], path + (k,)) if k in steps else None
                        for k in range(positions[-1] + 1)]
            issue(
                "conflicting_structure",
                "The same value has both object fields and array elements.",
                "Keep only the intended object or array alternative.",
                record,
                path,
                locate(record, path, descendants=True),
            )
            return {}

        def locate(record, path, descendants=False):
            if descendants:
                found = [
                    loc
                    for (rec, p), locs in origins.items()
                    if rec == record and p[: len(path)] == path
                    for loc in locs
                ]
                if found:
                    return list(dict.fromkeys(found))
            if (record, path) in origins:
                return origins[(record, path)]
            abstract = abstract_path(path)
            for cut in range(len(abstract), -1, -1):
                candidate = abstract[:cut]
                for sheet in self.layout.sheets:
                    if candidate not in sheet.local_nodes:
                        continue
                    indices = tuple(p for p in path[: len(sheet.path)] if isinstance(p, int))
                    row = row_numbers.get(sheet.name, {}).get((record, indices))
                    if row is not None:
                        columns = [
                            c
                            for c in sheet.columns[sheet.key_count :]
                            if c.path == candidate and c.kind != "state"
                        ]
                        if not columns:
                            columns = [
                                c
                                for c in sheet.columns[sheet.key_count :]
                                if c.path[: len(candidate)] == candidate
                            ]
                        return [
                            Location(sheet.name, f"{get_column_letter(c.index + 1)}{row}") for c in columns
                        ] or [Location(sheet.name, f"A{row}")]
            return []

        records = {record: build(record, trees[record]) for record in sorted(trees)}
        if not issues:
            for record, value in records.items():
                issues.extend(self._validation_issues(record, value, locate, implicit_nulls))
        if issues:
            raise WorkbookError(issues)
        return records
