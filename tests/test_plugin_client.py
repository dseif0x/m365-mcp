# Offline test of the agents-operator plugin client against a fake hub on
# localhost (register, emit, batching, retry on 503, no retry on 400,
# heartbeat, /self):  python -m pytest tests/test_plugin_client.py
import json
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

sys.path.insert(0, str(__import__("pathlib").Path(__file__).resolve().parents[1]))
from m365_mcp.plugin_client import PluginClient, PluginError


class FakeHub:
    """Records every request; answers from `script` (status codes, consumed
    in order) and then with the normal answer for the endpoint."""

    def __init__(self):
        self.requests = []
        self.script = []
        hub = self

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *a):
                pass

            def _answer(self):
                n = int(self.headers.get("content-length") or 0)
                body = json.loads(self.rfile.read(n)) if n else None
                hub.requests.append((self.command, self.path, self.headers.get("authorization"), body))
                status = hub.script.pop(0) if hub.script else None
                if status is None:
                    if self.path == "/api/v1/plugin/events":
                        status, out = 202, {"accepted": len(body["events"]), "duplicates": 0}
                    elif self.path == "/api/v1/plugin/self":
                        status, out = 200, {"id": "p1", "name": "icloud", "owner": "dan", "routines": 3}
                    else:
                        status, out = 200, {"id": "p1", "name": body["name"], "owner": "dan"}
                else:
                    out = {"error": f"scripted {status}"}
                raw = json.dumps(out).encode()
                self.send_response(status)
                self.send_header("content-type", "application/json")
                self.send_header("content-length", str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)

            do_GET = do_PUT = do_POST = _answer

        self.server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        self.url = f"http://127.0.0.1:{self.server.server_address[1]}"
        threading.Thread(target=self.server.serve_forever, daemon=True).start()

    def close(self):
        self.server.shutdown()
        self.server.server_close()


MANIFEST = {"name": "test", "events": [{"type": "thing.happened"}]}


def ev(i, **kw):
    return {"type": "thing.happened", "dedupe_key": f"k{i}", **kw}


def client_for(hub, **kw):
    return PluginClient(hub.url + "/", "tok", backoff=0.01, **kw)


def test_register_and_self():
    hub = FakeHub()
    try:
        c = client_for(hub)
        assert c.register(MANIFEST) == {"id": "p1", "name": "test", "owner": "dan"}
        method, path, auth, body = hub.requests[-1]
        assert (method, path, auth, body) == ("PUT", "/api/v1/plugin/manifest", "Bearer tok", MANIFEST)
        assert c.self_check()["routines"] == 3
        assert hub.requests[-1][:2] == ("GET", "/api/v1/plugin/self")
        hub.script = [401]
        assert c.register(MANIFEST) is None  # logged, no retry
        assert len(hub.requests) == 3
        hub.script = [401]
        try:
            c.self_check()
            raise AssertionError("expected PluginError")
        except PluginError as e:
            assert e.status == 401
    finally:
        hub.close()


def test_emit_single_and_batches():
    hub = FakeHub()
    try:
        c = client_for(hub)
        assert c.emit(ev(1, subject="s" * 300, text="ü" * 40000))
        method, path, auth, body = hub.requests[-1]
        assert (method, path, auth) == ("POST", "/api/v1/plugin/events", "Bearer tok")
        sent = body["events"]
        assert len(sent) == 1 and sent[0]["dedupe_key"] == "k1"
        assert len(sent[0]["subject"]) == 200 and len(sent[0]["text"].encode()) <= 64 * 1024
        hub.requests.clear()
        assert c.emit([ev(i) for i in range(250)])
        assert [len(r[3]["events"]) for r in hub.requests] == [100, 100, 50]
        try:
            c.emit({"type": "thing.happened"})
            raise AssertionError("expected ValueError for a missing dedupe_key")
        except ValueError:
            pass
    finally:
        hub.close()


def test_retry_on_503():
    hub = FakeHub()
    try:
        c = client_for(hub, retries=3)
        hub.script = [503, 502]
        assert c.emit(ev(1))
        assert len(hub.requests) == 3 and all(r[3]["events"][0]["dedupe_key"] == "k1" for r in hub.requests)
        hub.requests.clear()
        hub.script = [503] * 10
        assert not c.emit(ev(2))  # not delivered: the caller keeps it
        assert len(hub.requests) == 4  # first try + 3 retries
    finally:
        hub.close()


def test_retry_on_network_error():
    hub = FakeHub()
    url = hub.url
    hub.close()  # nothing listens there any more
    c = PluginClient(url, "tok", backoff=0.01, retries=2, timeout=2)
    assert not c.emit(ev(1))
    assert c.register(MANIFEST) is None


def test_no_retry_on_400():
    hub = FakeHub()
    try:
        c = client_for(hub)
        hub.script = [400]
        assert c.emit([ev(1)])  # final: settled, logged, not retried
        assert len(hub.requests) == 1
        hub.requests.clear()
        hub.script = [400]  # first batch refused, second still sent
        assert c.emit([ev(i) for i in range(150)])
        assert [len(r[3]["events"]) for r in hub.requests] == [100, 50]
    finally:
        hub.close()


def test_heartbeat():
    hub = FakeHub()
    try:
        c = client_for(hub)
        c.start(MANIFEST, interval=0.05)
        deadline = time.time() + 5
        while time.time() < deadline and len(hub.requests) < 3:
            time.sleep(0.01)
        c.stop()
        puts = [r for r in hub.requests if r[:2] == ("PUT", "/api/v1/plugin/manifest")]
        assert len(puts) >= 3 and all(r[3] == MANIFEST for r in puts)
        n = len(hub.requests)
        time.sleep(0.2)
        assert len(hub.requests) == n  # stopped
    finally:
        hub.close()


def test_heartbeat_survives_hub_down():
    hub = FakeHub()
    try:
        c = client_for(hub, retries=0)
        hub.script = [503, 503]
        c.start(MANIFEST, interval=0.05)
        deadline = time.time() + 5
        while time.time() < deadline and len(hub.requests) < 3:
            time.sleep(0.01)
        c.stop()
        assert len(hub.requests) >= 3  # kept beating after two failures
    finally:
        hub.close()


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
    print("ok")
