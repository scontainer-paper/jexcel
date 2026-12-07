"""In-memory worksheet input using the same importer as native XLSX files."""

import json
from dataclasses import asdict, dataclass


@dataclass(slots=True)
class Cell:
    value: object
    data_type: str = "s"


class Table:
    def __init__(self, rows):
        self.rows = rows

    def iter_rows(self, values_only=False):
        for row in self.rows:
            yield tuple(row) if values_only else tuple(Cell(v) for v in row)


class TableBook:
    def __init__(self, handler, tables):
        from .engine import META

        self.tables = {}
        for sheet in handler.layout.sheets:
            if sheet.name not in tables:
                continue
            header = [row.copy() for row in sheet.header]
            for col in sheet.columns:
                if col.kind == "link":
                    header[len(col.heading) - 1][col.index] = "Open entries"
            self.tables[sheet.name] = Table(header + list(tables[sheet.name]))
        meta = {"version": handler.format_version, "schema": handler.schema,
                "schema_hash": handler.schema_hash, "options": asdict(handler.options)}
        self.tables[META] = Table([[json.dumps(meta)]])
        self.sheetnames = list(self.tables)

    def __getitem__(self, name):
        return self.tables[name]
