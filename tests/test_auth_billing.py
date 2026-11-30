"""Auth and billing tests. The audit pipeline and Supabase are stubbed: no AI calls, no network."""
import io
import os
import sys
import zipfile

import pytest

os.environ["PRO_REQUIRE_AUTH"] = "1"
os.environ["SUPABASE_URL"] = "https://fake.supabase.test"
os.environ["SUPABASE_ANON_KEY"] = "anon-key"
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))

from fastapi.testclient import TestClient  # noqa: E402

import billing  # noqa: E402
import main  # noqa: E402

TOKENS = {"tok-alice-" + "x" * 20: "alice", "tok-bob-" + "x" * 20: "bob"}
CREDITS = {"alice": 30, "bob": 5}
SPENT: list[tuple[str, int, str]] = []


class FakeResponse:
    def __init__(self, status, body=None, text=""):
        self.status_code, self._body, self.text = status, body, text or str(body)

    def json(self):
        return self._body


class FakeClient:
    def __init__(self, *a, **kw): pass
    async def __aenter__(self): return self
    async def __aexit__(self, *a): return False

    @staticmethod
    def _user(headers):
        return TOKENS.get(headers["Authorization"][7:])

    async def get(self, url, headers=None, params=None):
        uid = self._user(headers)
        if url.endswith("/auth/v1/user"):
            return FakeResponse(200, {"id": uid, "email": f"{uid}@x.test"}) if uid else FakeResponse(401, {})
        if url.endswith("/rest/v1/profiles"):
            return FakeResponse(200, [{"credits": CREDITS[uid]}])
        raise AssertionError(url)

    async def post(self, url, headers=None, json=None):
        uid = self._user(headers)
        assert url.endswith("/rest/v1/rpc/spend_credits")
        if CREDITS[uid] < json["p_amount"]:
            return FakeResponse(400, text="insufficient_credits")
        CREDITS[uid] -= json["p_amount"]
        SPENT.append((uid, json["p_amount"], json["p_type"]))
        return FakeResponse(200, CREDITS[uid])


def _zip_bytes():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("report.txt", "ok")
    return buf.getvalue()


async def _fake_pipeline(content, filename, audit_id):
    yield "progress", {"stage": "x", "message": "working", "pct": 50}
    yield "result", {"zip_bytes": _zip_bytes(), "comments": 3}


@pytest.fixture(autouse=True)
def stubs(monkeypatch):
    monkeypatch.setattr(billing.httpx, "AsyncClient", FakeClient)
    monkeypatch.setattr(main, "_audit_pipeline", _fake_pipeline)
    billing._token_cache.clear(); billing._paid.clear(); main._RESULTS.clear(); main._ACTIVE_USERS.clear()
    CREDITS.update(alice=30, bob=5); SPENT.clear()


client = TestClient(main.app)
FILE = {"file": ("thesis.docx", b"PK-fake", "application/octet-stream")}


def auth(name):
    return {"Authorization": f"Bearer {next(t for t, n in TOKENS.items() if n == name)}"}


def run_stream(name):
    r = client.post("/audit/stream", files=FILE, headers=auth(name))
    assert r.status_code == 200, r.text
    done = [b for b in r.text.split("\n\n") if b.startswith("event: done")]
    assert done, r.text
    import json
    return json.loads(done[0].split("data:", 1)[1])["audit_id"]


def test_no_token_is_rejected():
    assert client.post("/audit/stream", files=FILE).status_code == 401
    assert client.post("/audit", files=FILE).status_code == 401


def test_bad_token_is_rejected():
    r = client.post("/audit/stream", files=FILE, headers={"Authorization": "Bearer " + "z" * 30})
    assert r.status_code == 401


def test_insufficient_credits_blocked_before_audit_runs():
    r = client.post("/audit/stream", files=FILE, headers=auth("bob"))
    assert r.status_code == 402
    assert SPENT == []


def test_charged_once_at_download_not_at_audit():
    audit_id = run_stream("alice")
    assert SPENT == []                                   # audit alone is free
    assert client.get(f"/audit/download/{audit_id}", headers=auth("alice")).status_code == 200
    assert client.get(f"/audit/download/{audit_id}", headers=auth("alice")).status_code == 200
    assert SPENT == [("alice", 15, "thesissifu_pro_audit")]  # re-download not charged twice
    assert CREDITS["alice"] == 15


def test_download_requires_token_and_owner():
    audit_id = run_stream("alice")
    assert client.get(f"/audit/download/{audit_id}").status_code == 401
    assert client.get(f"/audit/download/{audit_id}", headers=auth("bob")).status_code == 404
    assert SPENT == []


def test_audit_ids_are_unique_per_upload():
    assert run_stream("alice") != run_stream("alice")


def test_legacy_audit_endpoint_charges_after_success():
    r = client.post("/audit", files=FILE, headers=auth("alice"))
    assert r.status_code == 200
    assert SPENT == [("alice", 15, "thesissifu_pro_audit")]


def test_upload_size_limit(monkeypatch):
    monkeypatch.setattr(main, "MAX_UPLOAD_MB", 0)
    r = client.post("/audit/stream", files=FILE, headers=auth("alice"))
    assert r.status_code == 413
    assert SPENT == []


def test_one_active_audit_per_user():
    main._ACTIVE_USERS.add("alice")
    r = client.post("/audit/stream", files=FILE, headers=auth("alice"))
    assert "already have an audit running" in r.text
    assert "alice" in main._ACTIVE_USERS   # the running audit's slot is not released by the rejected one


def test_slot_released_after_audit():
    run_stream("alice")
    assert "alice" not in main._ACTIVE_USERS


def test_health_reports_auth_state():
    assert client.get("/health").json()["auth"] == "enabled"
