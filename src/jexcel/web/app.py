"""Local-first HTTP application. Run with jexcel-web."""

import argparse
import json
import os
from pathlib import Path
from urllib.parse import urlparse

from fastapi import FastAPI, Request
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
from starlette.concurrency import run_in_threadpool

from ..errors import WorkbookError
from .service import Project, Store, describe, make_handler

STATIC = Path(__file__).parent / "static"


class SchemaRequest(BaseModel):
    schema_value: dict | bool = Field(alias="schema")
    state: bool = True
    inline_scalars: bool = False


class EditRequest(BaseModel):
    revision: int
    patches: list[dict]
    transaction: str | None = Field(default=None, max_length=128)


class ExampleRequest(SchemaRequest):
    count: int = Field(default=3, ge=1, le=20)
    seed: int = 0


def create_app(directory=None):
    app = FastAPI(title="JExcel", docs_url="/api/docs")
    default_directory = Path.home() / ".local/share/jexcel"
    legacy_directory = Path.home() / ".local/share/dcexcel"
    if not default_directory.exists() and (legacy_directory / "projects.sqlite3").exists():
        default_directory = legacy_directory
    store = Store(directory or os.environ.get("JEXCEL_DATA_DIR")
                  or os.environ.get("DCEXCEL_DATA_DIR") or default_directory)
    app.state.store = store

    @app.middleware("http")
    async def same_origin(request, call_next):
        origin = request.headers.get("origin")
        if origin and urlparse(origin).netloc != request.headers.get("host"):
            return JSONResponse({"detail": "Cross-origin requests are disabled."}, status_code=403)
        if int(request.headers.get("content-length", "0")) > 50_000_000:
            return JSONResponse({"detail": "Request exceeds 50 MB."}, status_code=413)
        response = await call_next(request)
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["Referrer-Policy"] = "same-origin"
        response.headers["Cache-Control"] = "no-store" if request.url.path.startswith("/api") else "no-cache"
        return response

    @app.exception_handler(ValueError)
    async def value_error(request, exc):
        if isinstance(exc, WorkbookError):
            return JSONResponse(exc.to_dict(), status_code=422)
        return JSONResponse({"detail": str(exc)}, status_code=422)

    @app.exception_handler(RuntimeError)
    async def conflict(request, exc):
        return JSONResponse({"detail": str(exc)}, status_code=409)

    @app.exception_handler(KeyError)
    async def not_found(request, exc):
        return JSONResponse({"detail": "Workbook or field not found."}, status_code=404)

    @app.get("/")
    def index():
        return FileResponse(STATIC / "index.html")

    @app.post("/api/schema")
    def schema_preview(body: SchemaRequest):
        handler, changes = make_handler(body.schema_value, body.state, inline_scalars=body.inline_scalars)
        return {"schema": handler.schema, "changes": changes, "sheets": describe(handler)}

    @app.post("/api/projects")
    def create(body: SchemaRequest):
        project = Project(body.schema_value, body.state, inline_scalars=body.inline_scalars)
        store.save(project)
        return project.snapshot()

    @app.get("/api/projects/{ident}")
    def load(ident: str):
        project = store.get(ident)
        with project.lock:
            return project.snapshot()

    @app.post("/api/examples")
    def examples(body: ExampleRequest):
        project = Project(body.schema_value, body.state, inline_scalars=body.inline_scalars)
        project.populate_examples(body.count, body.seed)
        store.save(project)
        return project.snapshot()

    @app.patch("/api/projects/{ident}/cells")
    def edit(ident: str, body: EditRequest):
        project = store.get(ident)
        with project.lock:
            previous = ({name: rows.copy() for name, rows in project.tables.items()},
                        project.revision, project.last_transaction)
            try:
                result = project.edit(body.patches, body.revision, body.transaction)
                store.save(project)
            except Exception:
                project.tables, project.revision, project.last_transaction = previous
                raise
            return result

    @app.post("/api/projects/{ident}/validate")
    def validate(ident: str):
        project = store.get(ident)
        with project.lock:
            return project.validate()

    @app.get("/api/projects/{ident}/excel")
    def excel(ident: str, blank: bool = False):
        project = store.get(ident)
        with project.lock:
            filename = "blank-template.xlsx" if blank else "example-data.xlsx" if project.is_example else "filled-workbook.xlsx"
            return Response(project.xlsx(blank), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            headers={"Content-Disposition": f'attachment; filename="{filename}"'})

    @app.post("/api/projects/{ident}/excel")
    async def upload(ident: str, request: Request, revision: int):
        contents = await request.body()
        if len(contents) > 50_000_000:
            raise ValueError("Workbook exceeds 50 MB.")

        def apply():
            project = store.get(ident)
            with project.lock:
                result = project.import_xlsx(contents, revision)
                store.save(project)
                return result

        return await run_in_threadpool(apply)

    @app.get("/api/projects/{ident}/json")
    def export_json(ident: str, revision: int, shape: str = "records"):
        project = store.get(ident)
        with project.lock:
            if project.revision != revision:
                raise RuntimeError("The workbook has changed. Check it again before exporting.")
            records = project.handler.read_tables(project.tables)
            if not records:
                raise ValueError("Fill at least one record before exporting.")
            if shape == "single":
                if len(records) != 1:
                    raise ValueError("Single-record export requires exactly one record.")
                result = next(iter(records.values()))
            elif shape == "list":
                result = list(records.values())
            elif shape == "records":
                result = records
            else:
                raise ValueError("Unknown JSON output shape.")
            return Response(json.dumps(result, indent=2, ensure_ascii=False, allow_nan=False),
                            media_type="application/json",
                            headers={"Content-Disposition": 'attachment; filename="records.json"'})

    app.mount("/static", StaticFiles(directory=STATIC), name="static")
    return app


def main():
    import uvicorn

    parser = argparse.ArgumentParser(description="Run the local JExcel workbook editor.")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--data-dir", type=Path)
    args = parser.parse_args()
    uvicorn.run(create_app(args.data_dir), host=args.host, port=args.port)


if __name__ == "__main__":
    main()
