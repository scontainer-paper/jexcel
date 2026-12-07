"""Command-line workflow for templates, data conversion, and validation."""

import argparse
import json
import sys
from pathlib import Path
from time import perf_counter

from . import ExcelHandler, Options, SchemaError, WorkbookError
from .engine import atomic_path
from .feedback import annotate


def write_json(path, value):
    with atomic_path(path) as temporary:
        Path(temporary).write_text(json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False) + "\n")


def read_json(path):
    return json.loads(
        Path(path).read_text(),
        parse_constant=lambda v: (_ for _ in ()).throw(ValueError(f"Invalid JSON number {v}")),
    )


def options(args):
    simple = args.profile == "simple"
    return Options(
        state=(args.state == "full") if args.state else not simple,
        inline_scalars=args.inline_scalars if args.inline_scalars is not None else simple,
        separator=args.separator,
    )


def parser():
    cli = argparse.ArgumentParser(description="Generate fillable Excel files directly from JSON Schema.")
    commands = cli.add_subparsers(dest="command", required=True)
    for name in ("template", "export", "layout"):
        sub = commands.add_parser(name)
        sub.add_argument("schema", type=Path)
        if name == "export":
            sub.add_argument("data", type=Path)
            sub.add_argument("--input-format", choices=["records", "single", "list"], default="records")
            sub.add_argument("--id-field", help="Use this field as the record ID when reading a list.")
        sub.add_argument("output", type=Path)
        sub.add_argument("--profile", choices=["full", "simple"], default="full")
        sub.add_argument("--state", choices=["full", "omit"])
        sub.add_argument("--inline-scalars", action=argparse.BooleanOptionalAction, default=None)
        sub.add_argument("--separator", default="@")
        if name == "template":
            sub.add_argument("--entry-rows", type=int, default=20)
    sub = commands.add_parser("import")
    sub.add_argument("workbook", type=Path)
    sub.add_argument("output", type=Path)
    sub.add_argument("--errors", type=Path)
    sub = commands.add_parser("validate")
    sub.add_argument("workbook", type=Path)
    sub.add_argument("--report", type=Path)
    sub.add_argument("--annotated", type=Path)
    return cli


def main(argv=None):
    args = parser().parse_args(argv)
    start = perf_counter()
    try:
        if args.command in ("import", "validate"):
            handler = ExcelHandler.from_workbook(args.workbook)
            data = handler.read(args.workbook)
            result = {"valid": True, "records": len(data), "errors": []}
            if args.command == "import":
                write_json(args.output, data)
            elif args.report:
                write_json(args.report, result)
        else:
            handler = ExcelHandler(read_json(args.schema), options(args))
            if args.command == "layout":
                result = handler.layout.describe()
                write_json(args.output, result)
            elif args.command == "template":
                result = handler.template(args.output, entry_rows=args.entry_rows)
            else:
                data = read_json(args.data)
                if args.input_format == "single":
                    data = {"r1": data}
                elif args.input_format == "list":
                    if not isinstance(data, list):
                        raise ValueError("--input-format list requires a JSON array of records.")
                    ids = [str(d[args.id_field]) if args.id_field else str(i + 1) for i, d in enumerate(data)]
                    if len(ids) != len(set(ids)):
                        raise ValueError("Data IDs must be unique.")
                    data = dict(zip(ids, data, strict=True))
                result = handler.export(data, args.output)
        result["seconds"] = round(perf_counter() - start, 6)
        print(json.dumps(result, ensure_ascii=False))
        return 0
    except WorkbookError as exc:
        result = exc.to_dict()
        report = getattr(args, "report", None) or getattr(args, "errors", None)
        if report:
            write_json(report, result)
        if getattr(args, "annotated", None):
            annotate(args.workbook, args.annotated, exc.issues)
        print(json.dumps(result, ensure_ascii=False), file=sys.stderr)
        return 2
    except (SchemaError, ValueError, OSError, KeyError) as exc:
        print(json.dumps({"valid": False, "error": str(exc)}), file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
