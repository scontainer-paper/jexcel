"""Structured validation findings, suitable for a CLI or a future user interface."""

from dataclasses import asdict, dataclass, field


def pointer(path):
    return "".join("/" + str(p).replace("~", "~0").replace("/", "~1") for p in path)


@dataclass(frozen=True)
class Location:
    sheet: str
    cell: str


@dataclass
class Issue:
    code: str
    message: str
    suggestion: str
    record: str | None = None
    path: str = ""
    locations: list[Location] = field(default_factory=list)

    def to_dict(self):
        return asdict(self)


class SchemaError(ValueError):
    pass


class WorkbookError(ValueError):
    def __init__(self, issues):
        self.issues = list(issues)
        super().__init__(
            "\n".join(
                f"{i.code}: {i.message}"
                + (" [" + ", ".join(f"{p.sheet}!{p.cell}" for p in i.locations) + "]" if i.locations else "")
                for i in self.issues
            )
        )

    def to_dict(self):
        return {"valid": False, "errors": [i.to_dict() for i in self.issues]}
