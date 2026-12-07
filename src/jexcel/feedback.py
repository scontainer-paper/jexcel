"""Local error reports; optional explanation is separate from validation."""

import json
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill

from .engine import atomic_path


def annotate(source, destination, issues):
    if Path(source).resolve() == Path(destination).resolve():
        raise ValueError("Write the annotated workbook to a different file.")
    book = openpyxl.load_workbook(source)
    try:
        if "Validation" in book:
            del book["Validation"]
        report = book.create_sheet("Validation")
        report.append(["Code", "Data ID", "JSON path", "Cells", "Reason", "Suggested correction"])
        for issue in issues:
            cells = ", ".join(f"{p.sheet}!{p.cell}" for p in issue.locations)
            values = [issue.code, issue.record, issue.path, cells, issue.message, issue.suggestion]
            report.append(values)
            for cell in report[report.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
            for location in issue.locations:
                if location.sheet not in book:
                    continue
                cell = book[location.sheet][location.cell]
                cell.fill = PatternFill("solid", fgColor="FCE4D6")
                text = issue.message + "\n" + issue.suggestion
                if cell.comment:
                    text = cell.comment.text + "\n\n" + text
                cell.comment = Comment(text, "JExcel")
        for cell in report[1]:
            cell.font = Font(name="Helvetica Neue", size=10, bold=True)
        for col, width in {"A": 24, "B": 18, "C": 35, "D": 45, "E": 70, "F": 70}.items():
            report.column_dimensions[col].width = width
        report.freeze_panes = "A2"
        with atomic_path(destination) as temporary:
            book.save(temporary)
    finally:
        book.close()


def explain(issues, advisor):
    """Pass confirmed findings to a caller-supplied local or remote advisor.

    The advisor receives JSON-compatible findings and returns a string for each.
    Explanations supplement the fixed rule results; no corrections are applied.
    No data is sent anywhere unless the caller explicitly supplies an advisor.
    """
    findings = [issue.to_dict() for issue in issues]
    texts = advisor(json.loads(json.dumps(findings)))
    if (
        not isinstance(texts, list)
        or len(texts) != len(findings)
        or any(not isinstance(t, str) for t in texts)
    ):
        raise ValueError("The advisor must return one explanation string for each finding.")
    return [{**finding, "explanation": text} for finding, text in zip(findings, texts, strict=True)]
