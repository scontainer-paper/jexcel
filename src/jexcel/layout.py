"""Deterministic worksheet boundaries, columns, and nested headings."""

import re
from dataclasses import asdict, dataclass, field

from .errors import SchemaError
from .schema import Node


@dataclass(frozen=True)
class Options:
    state: bool = True
    omit_index: bool = False
    inline_scalars: bool = False
    separator: str = "@"

    def __post_init__(self):
        # Retain the false metadata field so existing explicit-index workbooks open.
        if self.omit_index:
            raise ValueError("Array worksheets require explicit index columns.")
        if any(type(v) is not bool for v in (self.state, self.omit_index, self.inline_scalars)):
            raise ValueError("state, omit_index, and inline_scalars must be Boolean options.")
        if not isinstance(self.separator, str) or len(self.separator) != 1 or self.separator in '\r\n"':
            raise ValueError("The list separator must be one character other than a quote or newline.")


@dataclass
class Column:
    path: tuple
    kind: str
    heading: tuple[str, ...]
    index: int = 0
    target: str | None = None
    heading_hints: list[dict] = field(default_factory=list)
    choices: list[str] | None = None


@dataclass
class Sheet:
    name: str
    path: tuple
    node: Node
    parent: "Sheet | None"
    array_path: tuple | None
    columns: list[Column] = field(default_factory=list)
    local_nodes: dict = field(default_factory=dict)
    lookup: dict = field(default_factory=dict)
    header: list = field(default_factory=list)
    merges: list = field(default_factory=list)
    depth: int = 0
    key_count: int = 0

    @property
    def first_data_row(self):
        return len(self.header) + 1

    def col(self, path, kind):
        return self.lookup.get((path, kind))


class Layout:
    def __init__(self, root, options, *, inline_nulls=True):
        self.options = options
        self.inline_nulls = inline_nulls
        self.sheets = []
        self.by_path = {}
        self.nodes = {}
        self.root = self._sheet(root, (), None, None)

    def allows_null_gaps(self, sheet):
        """An omitted array position is null, never an inferred container."""
        return bool(sheet.depth) and (
            not self.options.state or not sheet.node.kinds & {"object", "array"}
        )

    def inline_kind(self, node):
        if (
            self.options.inline_scalars
            and node.kinds <= {"array", "null"}
            and "array" in node.kinds
            and node.items
            and node.items.kinds <= {"string", "number", "integer", "boolean", "null"}
            and (self.inline_nulls or "null" not in node.items.kinds)
            and len(node.items.scalar_kinds) == 1
        ):
            return next(iter(node.items.scalar_kinds))
        return None

    def _sheet(self, node, path, parent, array_path):
        n = len(self.sheets)
        label = "_".join(str(p) if p is not None else "items" for p in path)
        label = re.sub(r"[\[\]:*?/\\\x00-\x1f]", "_", label).strip("'")
        name = "Records" if not path else f"S{n:02d}_{label}"[:31]
        sheet = Sheet(name, path, node, parent, array_path, depth=path.count(None))
        self.sheets.append(sheet)
        self.by_path[path] = sheet
        sheet.key_count = 1 + sheet.depth
        sheet.columns = [Column((), "record", ("Data ID",))]
        labels = []
        field_name, dimension = "Item", 0
        for step in path:
            if step is None:
                dimension += 1
                labels.append(f"{field_name} index" + (f" {dimension}" if dimension > 1 else ""))
            else:
                field_name, dimension = step, 0
        for i in range(sheet.key_count - 1):
            sheet.columns.append(Column((), "index", (labels[i],)))

        def walk(current, absolute, labels):
            sheet.local_nodes[absolute] = current
            self.nodes[absolute] = current
            label = labels or ("Item" if path else "Record value",)
            if self.options.state and current.kinds & {"object", "array", "null", "string"}:
                sheet.columns.append(Column(absolute, "state", label + ("State",)))
            for kind in ("number", "string", "boolean"):
                if kind in current.scalar_kinds:
                    title = {"number": "Number", "string": "Text", "boolean": "Boolean"}[kind]
                    leaf = (title,) if len(current.kinds - {"null"}) > 1 else ("Value",)
                    sheet.columns.append(Column(absolute, kind, label + leaf))
            for key, child in current.properties.items():
                walk(child, absolute + (key,), labels + (child.title or key,))
            if "array" in current.kinds:
                inline = self.inline_kind(current)
                if inline:
                    heading = f"{inline.title()} list ({self.options.separator})"
                    sheet.columns.append(Column(absolute, "inline", label + (heading,)))
                elif current.items and current.items.kinds:
                    child = self._sheet(current.items, absolute + (None,), sheet, absolute)
                    sheet.columns.append(Column(absolute, "link", label + ("Entries",), target=child.name))

        walk(node, path, ())
        if len(sheet.columns) > 16384:
            raise SchemaError(f"{name} requires more than Excel's 16,384 columns.")
        for i, column in enumerate(sheet.columns):
            column.index = i
            sheet.lookup[(column.path, column.kind)] = column
        self._headers(sheet)
        return sheet

    @staticmethod
    def _headers(sheet):
        height = max(len(c.heading) for c in sheet.columns)
        # Groups share a horizontal span. A leaf occupies all remaining header
        # rows, so Data ID and parent indices span the complete header height.
        headings = [c.heading for c in sheet.columns]
        sheet.header = [[None] * len(headings) for _ in range(height)]
        for row in range(height):
            col = 0
            while col < len(headings):
                heading = headings[col]
                if row >= len(heading):
                    col += 1
                    continue
                text = heading[row]
                stop = col + 1
                if row == len(heading) - 1:
                    if row < height - 1:
                        sheet.merges.append((row, col, height - 1, col))
                else:
                    depth = len(sheet.path) + row + 1
                    while (
                        stop < len(headings)
                        and len(headings[stop]) > row + 1
                        and headings[stop][: row + 1] == heading[: row + 1]
                        and sheet.columns[stop].path[:depth] == sheet.columns[col].path[:depth]
                    ):
                        stop += 1
                sheet.header[row][col] = text or None
                if stop > col + 1:
                    sheet.merges.append((row, col, row, stop - 1))
                col = stop

    def describe(self):
        return {
            "options": asdict(self.options),
            "sheets": [
                {
                    "name": s.name,
                    "path": list(s.path),
                    "parent": s.parent.name if s.parent else None,
                    "first_data_row": s.first_data_row,
                    "header_merges": s.merges,
                    "null_gaps": self.allows_null_gaps(s),
                    "columns": [asdict(c) for c in s.columns],
                }
                for s in self.sheets
            ],
        }
