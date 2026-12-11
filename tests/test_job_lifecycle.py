import asyncio
import errno
import os
import socket
import subprocess
import sys
import time
from concurrent.futures import ThreadPoolExecutor

import httpx
import pytest
from fastapi.testclient import TestClient

from document_service.app import create_app
from document_service.config import Limits, Settings

PARSE = "/v1/office/parse"
PREVIEW = "/v1/office/preview.pdf"
TOKENS = '{"first":"test-first","second":"test-second","third":"test-third","last":"test-last"}'


def auth(token):
    return {"Authorization": f"Bearer test-{token}"}


def wait_for(condition, timeout=8):
    until = time.monotonic() + timeout
    while time.monotonic() < until:
        if condition():
            return
        time.sleep(0.04)
    pytest.fail("Condition did not become true")


@pytest.fixture
def server(tmp_path):
    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        port = sock.getsockname()[1]
    work = tmp_path / "jobs"
    children = tmp_path / "children"
    fake = tmp_path / "engine"
    fake.write_text(f"""#!{sys.executable}
import pathlib, subprocess, time
child = subprocess.Popen(["sleep", "30"])
pathlib.Path({str(children)!r}).write_text(str(child.pid))
time.sleep(30)
""")
    fake.chmod(0o700)
    env = {
        **os.environ,
        "DOCUMENT_PORT": str(port),
        "DOCUMENT_HOST": "127.0.0.1",
        "DOCUMENT_CLIENT_TOKENS": TOKENS,
        "DOCUMENT_WORK_ROOT": str(work),
        "DOCUMENT_SOFFICE": str(fake),
        "DOCUMENT_JOB_SECONDS": "4",
        "DOCUMENT_WAIT_SECONDS": "1",
        "DOCUMENT_UPLOAD_SECONDS": "3",
    }
    process = subprocess.Popen(
        [sys.executable, "-m", "document_service"],
        env=env,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    with httpx.Client(base_url=f"http://127.0.0.1:{port}", timeout=10, trust_env=False) as client:

        def ready():
            try:
                return client.get("/").status_code == 404
            except httpx.TransportError:
                return False

        try:
            wait_for(ready)
            yield client, port, work, children
        finally:
            process.terminate()
            process.wait(timeout=10)


def partial_request(port, token, path=PARSE):
    connection = socket.create_connection(("127.0.0.1", port), timeout=7)
    body_start = b'--testpart\r\nContent-Disposition: form-data; name="file"; filename="sample.docx"\r\n\r\n'
    header = (
        f"POST {path} HTTP/1.1\r\nHost: localhost\r\nAuthorization: Bearer test-{token}\r\n"
        "Content-Type: multipart/form-data; boundary=testpart\r\nContent-Length: 300\r\n\r\n"
    )
    connection.sendall(header.encode("ascii") + body_start)
    return connection


def proc_is_finished(pid):
    path = os.path.join("/proc", str(pid), "stat")
    try:
        with open(path, encoding="utf-8") as stat:
            # An already-killed orphan can briefly remain a zombie until adopted and reaped.
            return stat.read().rpartition(") ")[2].startswith("Z")
    except FileNotFoundError:
        return True


def test_admits_before_upload_and_releases_disconnected_request(server, word_file):
    client, port, work, _ = server
    args = {"files": {"file": ("sample.docx", word_file)}, "headers": auth("first")}
    with partial_request(port, "first"):
        wait_for(lambda: len(list(work.iterdir())) == 1)
        assert client.post(PARSE, **args).status_code == 429
        with partial_request(port, "second"), partial_request(port, "third"):
            wait_for(lambda: len(list(work.iterdir())) == 3)
            response = client.post(PARSE, files=args["files"], headers=auth("last"))
            assert (response.status_code, response.json()["code"]) == (503, "SERVICE_BUSY")
    wait_for(lambda: not list(work.iterdir()))
    assert client.post(PARSE, **args).status_code == 200


def test_upload_timeout_distinct_from_processing_timeout(server):
    _, port, work, _ = server
    with partial_request(port, "first") as sock:
        response = sock.recv(8192)
        assert response.startswith(b"HTTP/1.1 408")
    wait_for(lambda: not list(work.iterdir()))


def test_kills_slow_process_group_and_releases_queue(server, word_file):
    client, _, work, children = server
    files = {"file": ("sample.docx", word_file)}
    with ThreadPoolExecutor() as pool:
        slow = pool.submit(client.post, PREVIEW, files=files, headers=auth("first"))
        wait_for(children.exists)
        pid = int(children.read_text())
        queued = client.post(PARSE, files=files, headers=auth("second"))
        assert (queued.status_code, queued.json()["code"]) == (503, "SERVICE_BUSY")
        response = slow.result()
        assert (response.status_code, response.json()["code"]) == (504, "DOCUMENT_PROCESSING_TIMEOUT")
    wait_for(lambda: proc_is_finished(pid))
    wait_for(lambda: not list(work.iterdir()))
    assert client.post(PARSE, files=files, headers=auth("first")).status_code == 200


def test_unauthorized_request_never_receives_body(tmp_path):
    app = create_app(Settings(tokens={"first": "example"}, work_root=tmp_path))
    messages = []

    async def receive():
        raise AssertionError("body should not be read")

    async def send(message):
        messages.append(message)

    asyncio.run(
        app(
            {
                "type": "http",
                "http_version": "1.1",
                "method": "POST",
                "scheme": "http",
                "path": PARSE,
                "query_string": b"",
                "root_path": "",
                "headers": [],
                "client": ("127.0.0.1", 1),
                "server": ("127.0.0.1", 2),
                "asgi": {"version": "3.0", "spec_version": "2.4"},
            },
            receive,
            send,
        )
    )
    assert messages[0]["status"] == 401


def test_job_network_filter_denies_ip_connections():
    script = f"""
import socket
from document_service.sandbox import restrict_network
restrict_network()
for family in (socket.AF_INET, socket.AF_INET6):
    try:
        socket.socket(family, socket.SOCK_STREAM)
    except OSError as exc:
        assert exc.errno == {errno.EPERM}
    else:
        raise SystemExit("IP socket creation remained available")
a, b = socket.socketpair()
a.close()
b.close()
"""
    subprocess.run([sys.executable, "-c", script], check=True, timeout=15)


def test_response_completion_is_logged_as_success(tmp_path):
    from document_service.app import ResultResponse

    async def send_file():
        sent = asyncio.Event()
        result = []
        path = tmp_path / "result.json"
        path.write_text("{}")

        async def receive():
            await sent.wait()
            return {"type": "http.disconnect"}

        import document_service.app as service

        disconnect = asyncio.create_task(service.wait_disconnect(receive))
        response = ResultResponse(
            path,
            disconnect=disconnect,
            cleanup=lambda: None,
            log_result=result.append,
            send_seconds=1,
        )

        async def send(message):
            if message["type"] == "http.response.body" and not message["more_body"]:
                # Mimic a server notifying receive() before the file response closes its handle.
                sent.set()
                await asyncio.sleep(0)

        await response({"type": "http", "method": "POST", "headers": []}, receive, send)
        assert result == ["ok"]

    asyncio.run(send_file())


def test_response_send_deadline_releases_slot_and_workspace(tmp_path, monkeypatch, caplog):
    from document_service.app import ResultResponse

    monkeypatch.setattr(ResultResponse, "chunk_size", 32)
    settings = Settings(tokens={"first": "test-first"}, work_root=tmp_path, limits=Limits(send_seconds=1))
    app = create_app(settings)

    async def slow_response():
        arguments = {"headers": auth("first"), "files": {"file": ("sample.txt", b"hello\n" * 20)}}
        request = httpx.Request("POST", f"http://local{PARSE}", **arguments)
        payload = request.read()
        complete = False
        chunks = []

        async def receive():
            nonlocal complete
            if complete:
                await asyncio.Future()
            complete = True
            return {"type": "http.request", "body": payload, "more_body": False}

        async def send(message):
            if message["type"] == "http.response.body":
                await asyncio.sleep(0.4)
                chunks.append(message["more_body"])

        with caplog.at_level("INFO", logger="document_service"), pytest.raises(TimeoutError):
            await app(
                {
                    "type": "http",
                    "method": "POST",
                    "path": PARSE,
                    "headers": [(name.lower(), value) for name, value in request.headers.raw],
                    "query_string": b"",
                    "scheme": "http",
                    "http_version": "1.1",
                },
                receive,
                send,
            )
        assert chunks and all(chunks)
        assert "result=RESPONSE_TIMEOUT" in caplog.text
        assert not list(tmp_path.iterdir())
        async with httpx.AsyncClient(
            transport=httpx.ASGITransport(app=app), base_url="http://local"
        ) as client:
            assert (await client.post(PARSE, **arguments)).status_code == 200

    asyncio.run(slow_response())


def test_health_probes_check_converter_without_api_credentials(tmp_path):
    engine = tmp_path / "engine"
    engine.write_text(
        f"#!{sys.executable}\nimport sys\nsys.exit(0 if sys.argv[1:] == ['--version'] else 5)\n"
    )
    engine.chmod(0o700)
    settings = Settings(
        tokens={"first": "test-first", "second": "test-second"}, work_root=tmp_path, soffice=str(engine)
    )
    with TestClient(create_app(settings)) as client:
        for endpoint in ("/health/live", "/health/ready"):
            response = client.get(endpoint)
            assert (response.status_code, response.json()) == (200, {"status": "ok"})
        engine.unlink()
        assert client.get("/health/live").status_code == 200
        response = client.get("/health/ready")
        assert (response.status_code, response.json()) == (
            503,
            {
                "status": "unavailable",
                "code": "SERVICE_UNAVAILABLE",
            },
        )
        for caller in ("first", "second"):
            assert (
                client.post(PARSE, headers=auth(caller), files={"file": ("ok.txt", b"ok")}).status_code == 200
            )


def test_readiness_timeout_reaps_converter_process_group(tmp_path):
    engine = tmp_path / "engine"
    child_pid = tmp_path / "child-pid"
    engine.write_text(f"""#!{sys.executable}
import pathlib, subprocess, time
child = subprocess.Popen(["sleep", "30"])
pathlib.Path({str(child_pid)!r}).write_text(str(child.pid))
time.sleep(30)
""")
    engine.chmod(0o700)
    settings = Settings(tokens={"first": "test-first"}, work_root=tmp_path, soffice=str(engine))
    with TestClient(create_app(settings)) as client:
        response = client.get("/health/ready")
        assert (response.status_code, response.json()["code"]) == (503, "SERVICE_UNAVAILABLE")
        pid = int(child_pid.read_text())
        wait_for(lambda: proc_is_finished(pid))
