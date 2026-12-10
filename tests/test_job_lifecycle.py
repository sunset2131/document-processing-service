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

from document_service.app import create_app
from document_service.config import Settings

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
        response = ResultResponse(path, disconnect=disconnect, cleanup=lambda: None, log_result=result.append)

        async def send(message):
            if message["type"] == "http.response.body" and not message["more_body"]:
                # Mimic a server notifying receive() before the file response closes its handle.
                sent.set()
                await asyncio.sleep(0)

        await response({"type": "http", "method": "POST", "headers": []}, receive, send)
        assert result == ["ok"]

    asyncio.run(send_file())
