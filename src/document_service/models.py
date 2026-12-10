from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal

from .config import Limits
from .errors import ServiceError

Block = dict[str, Any]
Location = dict[str, Any]


def location(**fields: Any) -> Location:
    return {"origin": "original", **fields}


def warning(code: str, message: str, position: Location | None = None) -> dict:
    return {"code": code, "message": message, **({"source_location": position} if position else {})}


@dataclass
class EmbeddedAttachment:
    id: str
    part: str | None
    name: str | None
    position: Location | None
    native: bool = False


@dataclass
class ParsedDocument:
    blocks: list[Block]
    text: str
    warnings: list[dict] = field(default_factory=list)
    embedded: list[EmbeddedAttachment] = field(default_factory=list)


@dataclass
class Budget:
    limits: Limits
    expanded: int = 0
    archive_entries: int = 0
    cells: int = 0
    input_pages: int = 0
    text_bytes: int = 0

    def add(self, name: str, amount: int, maximum: int, code: str = "INPUT_LIMIT_EXCEEDED") -> None:
        total = getattr(self, name) + amount
        if total > maximum:
            raise ServiceError(code)
        setattr(self, name, total)

    def add_text(self, text: str) -> None:
        count = len(text.encode("utf-8", errors="replace"))
        self.add("text_bytes", count, self.limits.json_bytes, "RESULT_LIMIT_EXCEEDED")

    def pages(self, amount: int) -> None:
        self.add("input_pages", amount, self.limits.pages, "RESULT_LIMIT_EXCEEDED")


@dataclass(frozen=True)
class Upload:
    name: str
    path: Path
    size: int


@dataclass(frozen=True)
class Job:
    request_id: str
    operation: Literal["parse", "preview"]
    upload: Upload
    markdown: bool = False
    attachments: bool = False


@dataclass(frozen=True)
class JobResult:
    path: Path
    media_type: str
