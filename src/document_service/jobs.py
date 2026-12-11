import asyncio
import json
import os
import signal
import subprocess
import sys
from collections.abc import Sequence
from dataclasses import asdict
from pathlib import Path

from .config import Settings
from .errors import ERRORS, ServiceError
from .models import Job, JobResult


def job_environment(workspace: Path) -> dict[str, str]:
    allowed = ("PATH", "LANG", "LC_ALL", "TZ", "FONTCONFIG_FILE", "FONTCONFIG_PATH")
    env = {key: os.environ[key] for key in allowed if key in os.environ}
    env.update({"HOME": str(workspace), "TMPDIR": str(workspace), "PYTHONUNBUFFERED": "1"})
    return env


async def reap(process: asyncio.subprocess.Process) -> None:
    def signal_group(value: int) -> None:
        try:
            os.killpg(process.pid, value)
        except ProcessLookupError:
            pass

    if process.returncode is None:
        signal_group(signal.SIGTERM)
        try:
            await asyncio.wait_for(process.wait(), 0.2)
        except TimeoutError:
            pass
    signal_group(signal.SIGKILL)
    await process.wait()


async def run_process(command: Sequence[str], workspace: Path, timeout: int) -> int:
    started = asyncio.create_task(
        asyncio.create_subprocess_exec(
            *command,
            start_new_session=True,
            env=job_environment(workspace),
            cwd=workspace,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    )
    try:
        async with asyncio.timeout(timeout):
            process = await asyncio.shield(started)
            return await process.wait()
    finally:
        if not started.cancelled():
            process = await started
            cleanup = asyncio.create_task(reap(process))
            try:
                await asyncio.shield(cleanup)
            except asyncio.CancelledError:
                await cleanup
                raise


async def run_job(job: Job, workspace: Path, settings: Settings) -> JobResult:
    serialized = asdict(job)
    serialized["upload"]["path"] = str(job.upload.path)
    (workspace / "job.json").write_text(
        json.dumps(
            {
                "job": serialized,
                "limits": asdict(settings.limits),
                "soffice": settings.soffice,
                "index_font": settings.index_font,
            }
        ),
        encoding="utf-8",
    )
    try:
        returncode = await run_process(
            (sys.executable, "-m", "document_service.worker", str(workspace)),
            workspace,
            settings.limits.job_seconds,
        )
    except TimeoutError as exc:
        raise ServiceError("DOCUMENT_PROCESSING_TIMEOUT") from exc

    status_path = workspace / "error.json"
    if status_path.exists():
        status = json.loads(status_path.read_text(encoding="utf-8"))
        code = status["code"]
        raise ServiceError(code if code in ERRORS else "INTERNAL_ERROR", diagnostic=status.get("diagnostic"))
    is_json = job.operation == "parse"
    path = workspace / ("result.json" if is_json else "result.pdf")
    if returncode or not path.is_file():
        raise ServiceError("INTERNAL_ERROR")
    return JobResult(path, "application/json" if is_json else "application/pdf")
