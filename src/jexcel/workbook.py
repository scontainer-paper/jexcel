"""Finalize merged headers without retaining worksheet data in memory."""

import os
import shutil
import tempfile
from copy import copy
from pathlib import Path
from zipfile import ZipFile

from openpyxl.utils import get_column_letter


def finalize_header_merges(path, sheets):
    """Add merge declarations to this package's own streaming XLSX output.

    XlsxWriter's constant-memory mode cannot write vertical merges across past
    rows. Header cells are therefore styled and written in row order first.
    This bounded-memory pass adds only the merge declarations, immediately after
    sheetData (our writer has no protection/filter elements preceding merges).
    Cell values, styles, hyperlinks, and data validation remain unchanged.
    """
    declarations = {}
    for i, sheet in enumerate(sheets, 1):
        if not sheet.merges:
            continue
        refs = []
        for r1, c1, r2, c2 in sheet.merges:
            ref = f"{get_column_letter(c1 + 1)}{r1 + 1}:{get_column_letter(c2 + 1)}{r2 + 1}"
            refs.append(f'<mergeCell ref="{ref}"/>')
        declarations[f"xl/worksheets/sheet{i}.xml"] = (
            f'<mergeCells count="{len(refs)}">' + "".join(refs) + "</mergeCells>"
        ).encode()
    if not declarations:
        return
    fd, temporary = tempfile.mkstemp(suffix=".xlsx", dir=Path(path).parent)
    os.close(fd)
    try:
        with ZipFile(path) as source, ZipFile(temporary, "w") as target:
            for entry in source.infolist():
                with source.open(entry) as inp, target.open(copy(entry), "w") as out:
                    addition = declarations.get(entry.filename)
                    if addition is None:
                        shutil.copyfileobj(inp, out, length=65536)
                        continue
                    marker, tail, inserted = b"</sheetData>", b"", False
                    while chunk := inp.read(65536):
                        data = tail + chunk
                        position = data.find(marker)
                        if position >= 0:
                            end = position + len(marker)
                            out.write(data[:end])
                            out.write(addition)
                            out.write(data[end:])
                            shutil.copyfileobj(inp, out, length=65536)
                            inserted = True
                            break
                        keep = len(marker) - 1
                        out.write(data[:-keep])
                        tail = data[-keep:]
                    if not inserted:
                        raise ValueError(f"Cannot finalize headers for {entry.filename}.")
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)
