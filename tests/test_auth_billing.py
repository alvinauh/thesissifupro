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

REAL_PIPELINE = main._audit_pipeline  # the autouse stub replaces main._audit_pipeline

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
def _docx_bytes(extra=0, entries=1):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for i in range(entries):
            z.writestr(f"word/part{i}.xml", "<x/>")
        if extra:
            z.writestr("word/media/big.bin", b"\0" * extra)
    return buf.getvalue()


FILE = {"file": ("thesis.docx", _docx_bytes(), "application/octet-stream")}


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


def test_zip_bomb_docx_rejected(monkeypatch):
    monkeypatch.setattr(main, "MAX_DOCX_UNZIPPED_MB", 1)
    bomb = {"file": ("thesis.docx", _docx_bytes(extra=3 * 1024 * 1024), "application/octet-stream")}
    r = client.post("/audit/stream", files=bomb, headers=auth("alice"))
    assert r.status_code == 413
    assert SPENT == []


def test_docx_with_too_many_entries_rejected(monkeypatch):
    monkeypatch.setattr(main, "MAX_DOCX_ENTRIES", 3)
    many = {"file": ("thesis.docx", _docx_bytes(entries=10), "application/octet-stream")}
    assert client.post("/audit/stream", files=many, headers=auth("alice")).status_code == 413


def test_non_zip_docx_rejected():
    bad = {"file": ("thesis.docx", b"PK-fake", "application/octet-stream")}
    assert client.post("/audit/stream", files=bad, headers=auth("alice")).status_code == 400


def test_corrupt_pdf_rejected():
    bad = {"file": ("thesis.pdf", b"not a pdf", "application/pdf")}
    assert client.post("/audit/stream", files=bad, headers=auth("alice")).status_code == 400


def test_queue_full_refused_before_upload_is_read(monkeypatch):
    monkeypatch.setattr(main, "MAX_PENDING_AUDITS", 2)
    main._ACTIVE_USERS.update({"u1", "u2"})
    r = client.post("/audit/stream", files=FILE, headers=auth("alice"))
    assert r.status_code == 503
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


def test_gemini_outage_aborts_without_a_report_or_charge(monkeypatch):
    """If every Gemini call fails, the audit must error out, not ship an empty 'complete' report."""
    import docx

    class DeadGemini:
        class aio:
            class models:
                @staticmethod
                async def generate_content(**kw):
                    raise RuntimeError("404 model retired")

    monkeypatch.setattr(main, "gemini_client", DeadGemini)
    monkeypatch.setattr(main, "_audit_pipeline", REAL_PIPELINE)
    d = docx.Document()
    for ch in ("CHAPTER 1 INTRODUCTION", "CHAPTER 2 LITERATURE REVIEW", "CHAPTER 3 METHODOLOGY"):
        d.add_heading(ch, 1)
        d.add_paragraph("This study examines how pupils learn to write. " * 20)
    buf = io.BytesIO()
    d.save(buf)
    r = client.post("/audit/stream", files={"file": ("t.docx", buf.getvalue(), "application/octet-stream")},
                    headers=auth("alice"))
    assert "event: error" in r.text and "No credits were charged" in r.text
    assert "event: done" not in r.text
    assert SPENT == []


# ── Report formatting ──────────────────────────────────────────

def test_safe_para_keeps_line_breaks():
    from reportlab.platypus import Paragraph  # noqa: F401
    style = main.pdf_styles()["Body"]
    p = main._safe_para("Issue: a<br/><br/><b>Recommendation:</b> b<br/>• item", style)
    assert p.text.count("<br/>") == 3          # was 0: every <br/> used to be stripped
    assert "<b>Recommendation:</b>" in p.text


def test_safe_para_still_strips_unknown_tags():
    style = main.pdf_styles()["Body"]
    assert "<script" not in main._safe_para("x <script>y</script> z", style).text


@pytest.mark.parametrize("v,expected", [("none", False), ("None.", False), ("N/A", False), ("", False),
                                        (None, False), ("Malaysian curriculum guidelines", True)])
def test_has_content(v, expected):
    assert main._has_content(v) is expected


def test_numbered_lists():
    assert main._numbered([], 6) == "NOT FOUND"
    assert main._numbered(["Only one?"], 6) == "Only one?"
    assert main._numbered(["A?", "B?"], 6) == "1. A?<br/>2. B?"


def test_comment_text_omits_empty_fields():
    c = main.ParagraphComment(chapter=1, para_index=0, page_estimate=2, para_excerpt="x",
                              subsection="1.2", subsection_title="Rationale", issue="I", recommendation="R",
                              literature_needed="none", theory_needed="N/A", severity="MODERATE")
    text = main._comment_text(c)
    assert "ISSUE: I" in text and "RECOMMENDATION: R" in text
    assert "LITERATURE" not in text and "THEORY" not in text


def test_classify_document_survives_null_fields(monkeypatch):
    import asyncio

    async def fake_json(prompt, context):
        return {"type": "PHD", "authors": None, "field": ["Education", "TESL"], "institution": "", "title": None}

    monkeypatch.setattr(main, "_gemini_json", fake_json)
    monkeypatch.setattr(main, "gemini_client", object())
    clf = asyncio.run(main.classify_document("some thesis text"))
    assert clf["type"] == "PHD"
    assert clf["authors"] == "UNKNOWN" and clf["institution"] == "UNKNOWN" and clf["title"] == "UNKNOWN"
    assert clf["field"] == "Education; TESL"
    assert len(clf["authors"]) > 0        # the builder calls len() on this
