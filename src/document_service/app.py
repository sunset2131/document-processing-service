import asyncio
import logging
import subprocess
import tempfile
import time
from contextlib import suppress
from pathlib import Path
from urllib.parse import quote
from uuid import uuid4

from fastapi import FastAPI, Request
from starlette.requests import ClientDisconnect
from starlette.responses import FileResponse, JSONResponse, Response

from .admission import Admission, authenticate
from .config import Settings
from .errors import ServiceError
from .ingest import FORMATS, extension, stage_upload
from .jobs import job_environment, run_job
from .models import Job

logger = logging.getLogger("document_service")


async def wait_disconnect(receive) -> None:
    while (await receive())["type"] != "http.disconnect":
        pass


async def until_disconnect(operation, disconnect: asyncio.Task):
    task = asyncio.create_task(operation)
    try:
        done, _ = await asyncio.wait((task, disconnect), return_when=asyncio.FIRST_COMPLETED)
        if task in done:
            return task.result()
        raise ClientDisconnect()
    finally:
        if not task.done():
            task.cancel()
            with suppress(asyncio.CancelledError):
                await task


class ResultResponse(FileResponse):
    def __init__(self, path, *, disconnect, cleanup, log_result, send_seconds, **kwargs):
        super().__init__(path, **kwargs)
        self.disconnect = disconnect
        self.cleanup = cleanup
        self.log_result = log_result
        self.send_seconds = send_seconds
        if "accept-ranges" in self.headers:
            del self.headers["accept-ranges"]

    async def __call__(self, scope, receive, send):
        # The contract returns the complete result. Keep one listener for client disconnect.
        headers = [(name, value) for name, value in scope["headers"] if name != b"range"]
        status = "RESPONSE_ABORTED"
        response_sent = False

        async def send_result(message):
            nonlocal response_sent
            if message["type"] == "http.response.pathsend" or (
                message["type"] == "http.response.body" and not message.get("more_body", False)
            ):
                response_sent = True
            await send(message)

        try:
            async with asyncio.timeout(self.send_seconds):
                await until_disconnect(
                    super().__call__({**scope, "headers": headers}, receive, send_result), self.disconnect
                )
            status = "ok"
        except TimeoutError:
            # The response may have started. Let the HTTP server close the incomplete response.
            status = "RESPONSE_TIMEOUT"
            raise
        except ClientDisconnect:
            # Uvicorn also wakes the monitor when the full response has been sent.
            status = "ok" if response_sent else "CLIENT_DISCONNECTED"
        finally:
            self.disconnect.cancel()
            self.cleanup()
            self.log_result(status)


def option(request: Request, name: str) -> bool:
    values = request.query_params.getlist(name)
    if not values:
        return False
    if len(values) != 1 or values[0].lower() not in {"true", "false"}:
        raise ServiceError("INVALID_REQUEST")
    return values[0].lower() == "true"


def create_app(settings: Settings | None = None) -> FastAPI:
    settings = settings or Settings.from_env()
    settings.work_root.mkdir(parents=True, exist_ok=True)
    admission = Admission(settings.limits.requests)
    app = FastAPI(openapi_url=None, docs_url=None, redoc_url=None)

    async def process(request: Request, operation: str) -> Response:
        request_id = uuid4().hex
        headers = {"X-Request-ID": request_id, "Cache-Control": "no-store"}
        reserved = False
        handed_off = False
        temporary = None
        disconnect = None
        caller = "-"
        kind = "-"
        size = 0
        started = time.monotonic()
        upload_ms = queue_ms = process_ms = 0

        def cleanup() -> None:
            if reserved:
                try:
                    if temporary is not None:
                        temporary.cleanup()
                finally:
                    admission.release(caller)

        async def execute(job, workspace):
            nonlocal queue_ms, process_ms
            queued = time.monotonic()
            try:
                async with asyncio.timeout(settings.limits.wait_seconds):
                    await admission.execution.acquire()
            except TimeoutError as exc:
                queue_ms = int((time.monotonic() - queued) * 1000)
                raise ServiceError("SERVICE_BUSY") from exc
            active = time.monotonic()
            queue_ms = int((active - queued) * 1000)
            try:
                return await run_job(job, workspace, settings)
            finally:
                process_ms = int((time.monotonic() - active) * 1000)
                admission.execution.release()

        def log_result(code: str) -> None:
            logger.info(
                "request_id=%s caller=%r op=%s format=%s bytes=%d upload_ms=%d queue_ms=%d "
                "process_ms=%d elapsed_ms=%d admitted=%d result=%s",
                request_id,
                caller,
                operation,
                kind if kind in FORMATS else "-",
                size,
                upload_ms,
                queue_ms,
                process_ms,
                (time.monotonic() - started) * 1000,
                len(admission.callers),
                code,
            )

        try:
            caller = authenticate(request.headers.get("authorization"), settings.tokens)
            admission.reserve(caller)
            reserved = True
            parse = operation == "parse"
            markdown = option(request, "includeMarkdown") if parse else False
            attachments = option(request, "parseAttachments" if parse else "renderAttachments")
            download = option(request, "download") if not parse else False
            temporary = tempfile.TemporaryDirectory(prefix="document-", dir=settings.work_root)
            workspace = Path(temporary.name).resolve()
            uploading = time.monotonic()
            try:
                upload = await stage_upload(
                    request, workspace, settings.limits.upload_bytes, settings.limits.upload_seconds
                )
            finally:
                upload_ms = int((time.monotonic() - uploading) * 1000)
            size = upload.size
            kind = extension(upload.name)
            disconnect = asyncio.create_task(wait_disconnect(request.receive))
            job = Job(request_id, operation, upload, markdown, attachments)
            result = await until_disconnect(execute(job, workspace), disconnect)
            if not parse:
                name = quote(Path(upload.name).stem + ".pdf", safe="")
                disposition = "attachment" if download else "inline"
                headers["Content-Disposition"] = f"{disposition}; filename*=UTF-8''{name}"
            response = ResultResponse(
                result.path,
                media_type=result.media_type,
                headers=headers,
                disconnect=disconnect,
                cleanup=cleanup,
                log_result=log_result,
                send_seconds=settings.limits.send_seconds,
            )
            handed_off = True
            return response
        except ClientDisconnect:
            log_result("CLIENT_DISCONNECTED")
            return Response(status_code=499, headers=headers)
        except Exception as exc:  # noqa: BLE001 - keep stack traces and paths out of HTTP responses.
            if not isinstance(exc, ServiceError):
                logger.error("request_id=%s unexpected_error_type=%s", request_id, type(exc).__name__)
                exc = ServiceError("INTERNAL_ERROR")
            if exc.diagnostic:
                logger.warning("request_id=%s code=%s conversion %s", request_id, exc.code, exc.diagnostic)
            if exc.detail.status == 401:
                headers["WWW-Authenticate"] = "Bearer"
            if exc.detail.status == 408:
                headers["Connection"] = "close"
            log_result(exc.code)
            return JSONResponse(
                {
                    "request_id": request_id,
                    "code": exc.code,
                    "message": exc.detail.message,
                    "retryable": exc.detail.retryable,
                },
                status_code=exc.detail.status,
                headers=headers,
            )
        finally:
            if not handed_off:
                if disconnect is not None:
                    disconnect.cancel()
                cleanup()

    @app.get("/health/live")
    async def live():
        return JSONResponse({"status": "ok"}, headers={"Cache-Control": "no-store"})

    @app.get("/health/ready")
    def ready():
        headers = {"Cache-Control": "no-store"}
        try:
            subprocess.run(
                [settings.soffice, "--version"],
                cwd=settings.work_root,
                env=job_environment(settings.work_root),
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=2,
                check=True,
            )
        except (OSError, subprocess.SubprocessError):
            return JSONResponse({"status": "unavailable", "code": "SERVICE_UNAVAILABLE"}, 503, headers)
        return JSONResponse({"status": "ok"}, headers=headers)

    @app.post("/v1/office/parse")
    async def parse_document(request: Request):
        return await process(request, "parse")

    @app.post("/v1/office/preview.pdf")
    async def preview_document(request: Request):
        return await process(request, "preview")

    return app
