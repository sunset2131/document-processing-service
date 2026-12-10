import asyncio
import secrets

from .errors import ServiceError


def authenticate(authorization: str | None, tokens: dict[str, str]) -> str:
    scheme, _, value = (authorization or "").partition(" ")
    if scheme.lower() == "bearer" and value.isascii():
        for caller, token in tokens.items():
            if secrets.compare_digest(token, value):
                return caller
    raise ServiceError("UNAUTHORIZED")


class Admission:
    """Admission and the FIFO semaphore share the single ASGI event loop."""

    def __init__(self, maximum: int):
        self.maximum = maximum
        self.callers: set[str] = set()
        self.execution = asyncio.Semaphore(1)

    def reserve(self, caller: str) -> None:
        if caller in self.callers:
            raise ServiceError("CALLER_BUSY")
        if len(self.callers) == self.maximum:
            raise ServiceError("SERVICE_BUSY")
        self.callers.add(caller)

    def release(self, caller: str) -> None:
        self.callers.remove(caller)
