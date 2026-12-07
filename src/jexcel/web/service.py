"""Persistent workbooks, canonical validation, and native Excel interchange."""

import io
import json
import math
import sqlite3
import tempfile
import threading
import time
import uuid
import zipfile
from dataclasses import asdict
from hashlib import sha256
from pathlib import Path

import openpyxl

from .. import ExcelHandler, Options, WorkbookError
from ..errors import SchemaError
from .policy import normalize_schema

MAX_ROWS = 100_000
MAX_CELLS = 2_000_000


def make_handler(schema, state=True, *, inline_scalars=False):
    normalized, changes = normalize_schema(schema)
    if normalized is False:
        raise SchemaError("A false root schema forbids every record. Define the record's fields or value type.")
    handler = ExcelHandler(normalized, Options(state=state, omit_index=False, inline_scalars=inline_scalars))
    if len(handler.layout.sheets) > 100 or any(len(s.columns) > 500 for s in handler.layout.sheets):
        raise SchemaError("The online editor supports up to 100 worksheets and 500 columns per worksheet.")
    return handler, changes


def describe(handler):
    sheets = handler.layout.describe()["sheets"]
    for spec, sheet in zip(sheets, handler.layout.sheets, strict=True):
        spec.update(firstRow=sheet.first_data_row, keyCount=sheet.key_count,
                    header=sheet.header, alternativeGroups=[],
                    nullGaps=handler.layout.allows_null_gaps(sheet))
        groups = {}
        if len(sheet.node.kinds) > 1:
            for col in sheet.columns[sheet.key_count:]:
                if col.kind in ("number", "string", "boolean"):
                    groups.setdefault(col.kind if col.path == sheet.path else "object", []).append(col.index)
        spec["alternativeGroups"] = list(groups.values())
        for col, native in zip(spec["columns"], sheet.columns, strict=True):
            if native.kind == "inline":
                col["itemKind"] = handler.layout.inline_kind(sheet.local_nodes[native.path])
                col["separator"] = handler.options.separator
            if native.kind == "state":
                kinds = sheet.local_nodes[native.path].kinds
                col["choices"] = [state for state, kind in (
                    ("emptyObj", "object"), ("emptyArr", "array"),
                    ("null", "null"), ("emptyString", "string")) if kind in kinds]
            elif native.kind == "boolean":
                col["choices"] = ["true", "false"]
            if native.choices is not None:
                col["choices"] = native.choices
            col["description"] = handler.guidance.at(native.path)["description"]
    return sheets


class Project:
    def __init__(self, schema, state=True, *, inline_scalars=False, ident=None, tables=None, revision=0, last_transaction=None,
                 is_example=False):
        self.handler, self.changes = make_handler(schema, state, inline_scalars=inline_scalars)
        self.id = ident or uuid.uuid4().hex
        self.tables = tables if tables is not None else {s.name: [] for s in self.handler.layout.sheets}
        self.revision = revision
        self.last_transaction = last_transaction
        self.is_example = is_example
        self.lock = threading.RLock()

    def validate(self):
        start = time.perf_counter()
        try:
            records = self.handler.read_tables(self.tables)
            result = {"valid": True, "errors": [], "recordCount": len(records)}
        except WorkbookError as exc:
            result = exc.to_dict()
        result.update(revision=self.revision, validationMs=(time.perf_counter() - start) * 1000)
        return result

    def snapshot(self):
        return {"id": self.id, "revision": self.revision, "schema": self.handler.schema,
                "isExample": self.is_example,
                "options": asdict(self.handler.options), "changes": self.changes,
                "sheets": [{**s, "rows": self.tables[s["name"]]} for s in describe(self.handler)],
                "validation": self.validate()}

    def edit(self, patches, revision, transaction=None):
        signature = sha256(json.dumps(patches, sort_keys=True, allow_nan=False).encode()).hexdigest()
        if transaction and self.last_transaction == [transaction, revision, signature]:
            return self.validate()
        if revision != self.revision:
            raise RuntimeError("This workbook changed in another tab. Reload it before editing.")
        if not isinstance(patches, list) or len(patches) > MAX_CELLS:
            raise ValueError("Invalid edit batch.")
        sizes = {s.name: len(s.columns) for s in self.handler.layout.sheets}
        staged = {}
        for patch in patches:
            name, row = patch["sheet"], patch["row"]
            if name not in sizes or type(row) is not int or not 0 <= row < MAX_ROWS:
                raise ValueError("Invalid worksheet or row.")
            key = (name, row)
            if key not in staged:
                staged[key] = self.tables[name][row].copy() if row < len(self.tables[name]) else [None] * sizes[name]
            for col, value in patch["cells"]:
                if type(col) is not int or not 0 <= col < sizes[name]:
                    raise ValueError("Invalid column.")
                if value is not None and type(value) not in {str, int, float, bool}:
                    raise ValueError("Enter one scalar value per cell.")
                if isinstance(value, float) and not math.isfinite(value):
                    raise ValueError("Enter a finite number.")
                if isinstance(value, str) and len(value) > 32767:
                    raise ValueError("A cell can contain at most 32,767 characters.")
                staged[key][col] = value
        lengths = {name: len(rows) for name, rows in self.tables.items()}
        for name, row in staged:
            lengths[name] = max(lengths[name], row + 1)
        if sum(lengths[name] * sizes[name] for name in lengths) > MAX_CELLS:
            raise ValueError("The workbook exceeds the online cell limit.")
        for (name, row), values in staged.items():
            while len(self.tables[name]) <= row:
                self.tables[name].append([None] * sizes[name])
            self.tables[name][row] = values
        self.revision += 1
        self.last_transaction = [transaction, revision, signature] if transaction else None
        return self.validate()

    def xlsx(self, blank=False):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "workbook.xlsx"
            self.handler.template(path, entry_rows=20 if blank else 0)
            if not blank:
                book = openpyxl.load_workbook(path, rich_text=True)
                for sheet in self.handler.layout.sheets:
                    for row, values in enumerate(self.tables[sheet.name], sheet.first_data_row):
                        for col, value in enumerate(values, 1):
                            cell = book[sheet.name].cell(row, col)
                            cell.value = value
                            if isinstance(value, str):
                                cell.data_type = "s"  # Never turn pasted text into a formula.
                book.save(path)
                book.close()
            return path.read_bytes()

    def populate_examples(self, count=3, seed=0):
        from ..examples import generate_examples

        records = generate_examples(self.handler.schema, count, state=self.handler.options.state, seed=seed)
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "examples.xlsx"
            self.handler.export(records, path)
            self.import_xlsx(path.read_bytes(), self.revision)
        self.is_example = True

    def import_xlsx(self, contents, revision):
        if revision != self.revision:
            raise RuntimeError("This workbook changed. Reload before importing.")
        try:
            with zipfile.ZipFile(io.BytesIO(contents)) as archive:
                if sum(item.file_size for item in archive.infolist()) > 250_000_000:
                    raise ValueError("Uncompressed workbook exceeds 250 MB.")
            book = openpyxl.load_workbook(io.BytesIO(contents), data_only=False, keep_links=False)
        except (zipfile.BadZipFile, OSError, KeyError) as exc:
            raise ValueError("Select a valid .xlsx workbook generated by JExcel.") from exc
        try:
            try:
                self.handler._read(book)
            except WorkbookError as exc:
                fatal = {"metadata", "schema_mismatch", "missing_sheet", "header", "extra_column", "cell_formula"}
                if any(i.code in fatal for i in exc.issues):
                    raise
            tables = {}
            for sheet in self.handler.layout.sheets:
                ws = book[sheet.name]
                if ws.max_row > MAX_ROWS + sheet.first_data_row:
                    raise ValueError("Worksheet exceeds 100,000 rows.")
                tables[sheet.name] = [list(row) for row in ws.iter_rows(
                    min_row=sheet.first_data_row, max_col=len(sheet.columns), values_only=True)]
            try:
                json.dumps(tables, allow_nan=False)
            except (TypeError, ValueError) as exc:
                raise ValueError("Cells must contain text, finite numbers, or Booleans. Enter dates as ISO text.") from exc
            if sum(len(rows) * len(next(s for s in self.handler.layout.sheets if s.name == name).columns)
                   for name, rows in tables.items()) > MAX_CELLS:
                raise ValueError("Workbook exceeds the online cell limit.")
            self.tables = tables
            self.revision += 1
            self.last_transaction = None
            self.is_example = False
        finally:
            book.close()
        return self.snapshot()


class Store:
    def __init__(self, directory):
        directory = Path(directory)
        directory.mkdir(parents=True, exist_ok=True)
        self.database = directory / "projects.sqlite3"
        self.projects = {}
        self.lock = threading.Lock()
        with sqlite3.connect(self.database) as db:
            db.execute("CREATE TABLE IF NOT EXISTS projects (id TEXT PRIMARY KEY, payload TEXT NOT NULL)")

    def save(self, project):
        payload = json.dumps({"schema": project.handler.schema, "state": project.handler.options.state,
                              "inline_scalars": project.handler.options.inline_scalars,
                              "tables": project.tables, "revision": project.revision,
                              "last_transaction": project.last_transaction,
                              "is_example": project.is_example}, allow_nan=False)
        with sqlite3.connect(self.database) as db:
            db.execute("INSERT OR REPLACE INTO projects VALUES (?, ?)", (project.id, payload))
        with self.lock:
            self.projects[project.id] = project

    def get(self, ident):
        with self.lock:
            if ident in self.projects:
                return self.projects[ident]
            with sqlite3.connect(self.database) as db:
                row = db.execute("SELECT payload FROM projects WHERE id=?", (ident,)).fetchone()
            if row is None:
                raise KeyError(ident)
            self.projects[ident] = Project(**json.loads(row[0]), ident=ident)
            return self.projects[ident]
