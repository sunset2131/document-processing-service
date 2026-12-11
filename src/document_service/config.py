import json
import os
import tempfile
from dataclasses import dataclass, fields
from pathlib import Path

MIB = 1024 * 1024


@dataclass(frozen=True)
class Limits:
    upload_bytes: int = 25 * MIB
    expanded_bytes: int = 128 * MIB
    part_bytes: int = 32 * MIB
    archive_entries: int = 5_000
    cells: int = 500_000
    attachments: int = 8
    pages: int = 200
    image_pixels: int = 25_000_000
    json_bytes: int = 32 * MIB
    pdf_bytes: int = 64 * MIB
    upload_seconds: int = 30
    wait_seconds: int = 5
    job_seconds: int = 60
    requests: int = 3
    send_seconds: int = 30

    @classmethod
    def from_env(cls) -> "Limits":
        defaults = cls()
        return cls(
            **{
                field.name: int(os.getenv(f"DOCUMENT_{field.name.upper()}", getattr(defaults, field.name)))
                for field in fields(cls)
            }
        )

    def __post_init__(self) -> None:
        if any(getattr(self, item.name) <= 0 for item in fields(self)):
            raise ValueError("All document limits must be positive")


@dataclass(frozen=True)
class Settings:
    tokens: dict[str, str]
    work_root: Path = Path(tempfile.gettempdir())
    limits: Limits = Limits()
    soffice: str = "soffice"
    index_font: str = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"

    def __post_init__(self) -> None:
        if (
            not isinstance(self.tokens, dict)
            or not self.tokens
            or any(
                not isinstance(name, str)
                or not name
                or not isinstance(token, str)
                or not token
                or not token.isascii()
                or any(char.isspace() for char in token)
                for name, token in self.tokens.items()
            )
        ):
            raise ValueError("Configure a JSON object with a non-empty Bearer token per caller")
        if len(set(self.tokens.values())) != len(self.tokens):
            raise ValueError("Caller tokens must be distinct")

    @classmethod
    def from_env(cls) -> "Settings":
        return cls(
            tokens=json.loads(os.environ.get("DOCUMENT_CLIENT_TOKENS", "{}")),
            work_root=Path(os.getenv("DOCUMENT_WORK_ROOT", tempfile.gettempdir())),
            limits=Limits.from_env(),
            soffice=os.getenv("DOCUMENT_SOFFICE", "soffice"),
            index_font=os.getenv("DOCUMENT_INDEX_FONT", cls.index_font),
        )
