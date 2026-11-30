"""Auth and credit billing for ThesisSifu Pro.

The website sends the user's Supabase access token. This service verifies it, checks the
balance before starting an audit, and charges once per audit when the ZIP is downloaded,
through the same `spend_credits` RPC the scanner and IdeaSifu use. The browser never
decides what is charged.

Environment:
  SUPABASE_URL, SUPABASE_ANON_KEY   required (the anon key is public, same as the website's)
  PRO_AUDIT_COST                    credits per audit (default 15)
  PRO_REQUIRE_AUTH                  "0" disables auth and billing for LOCAL TESTING ONLY
"""
from __future__ import annotations

import asyncio
import os
import time

import httpx
from fastapi import HTTPException, Request

SUPABASE_URL = os.environ.get("SUPABASE_URL", "").rstrip("/")
SUPABASE_ANON_KEY = os.environ.get("SUPABASE_ANON_KEY", "")
AUDIT_COST = int(os.environ.get("PRO_AUDIT_COST", 15))
REQUIRE_AUTH = os.environ.get("PRO_REQUIRE_AUTH", "1") != "0"

_token_cache: dict[str, tuple[float, dict]] = {}
_paid: set[tuple[str, str]] = set()
_charge_locks: dict[tuple[str, str], asyncio.Lock] = {}


def auth_status() -> str:
    if not REQUIRE_AUTH:
        return "disabled"
    return "enabled" if SUPABASE_URL and SUPABASE_ANON_KEY else "misconfigured"


async def require_user(request: Request) -> dict:
    """Return {'id', 'email', 'token'} for a verified Supabase user, else raise 401/503."""
    if not REQUIRE_AUTH:
        return {"id": "local-dev", "email": None, "token": ""}
    header = request.headers.get("authorization", "")
    if not header.lower().startswith("bearer ") or len(header) < 20:
        raise HTTPException(401, "Please sign in to run a ThesisSifu Pro audit.")
    token = header[7:].strip()

    cached = _token_cache.get(token)
    if cached and cached[0] > time.time():
        return cached[1]
    if not SUPABASE_URL or not SUPABASE_ANON_KEY:
        raise HTTPException(503, "Sign-in is not configured on the audit server.")
    try:
        async with httpx.AsyncClient(timeout=8) as hx:
            r = await hx.get(f"{SUPABASE_URL}/auth/v1/user",
                             headers={"apikey": SUPABASE_ANON_KEY, "Authorization": f"Bearer {token}"})
    except httpx.HTTPError:
        raise HTTPException(503, "Could not verify your session. Please try again.")
    if r.status_code != 200 or not r.json().get("id"):
        raise HTTPException(401, "Your session has expired. Please sign in again.")
    body = r.json()
    user = {"id": body["id"], "email": body.get("email"), "token": token}
    if len(_token_cache) > 2000:
        _token_cache.clear()
    _token_cache[token] = (time.time() + 60, user)
    return user


async def ensure_credits(user: dict) -> None:
    """Refuse to start an audit the user can't pay for. The actual charge happens at download."""
    if not REQUIRE_AUTH:
        return
    try:
        async with httpx.AsyncClient(timeout=8) as hx:
            r = await hx.get(f"{SUPABASE_URL}/rest/v1/profiles",
                             params={"select": "credits", "user_id": f"eq.{user['id']}"},
                             headers={"apikey": SUPABASE_ANON_KEY, "Authorization": f"Bearer {user['token']}"})
        rows = r.json() if r.status_code == 200 else None
    except (httpx.HTTPError, ValueError):
        raise HTTPException(503, "Could not check your credits. Please try again.")
    if not rows:
        raise HTTPException(503, "Could not check your credits. Please try again.")
    if int(rows[0].get("credits") or 0) < AUDIT_COST:
        raise HTTPException(402, f"Not enough credits. A Pro audit costs {AUDIT_COST}.")


async def charge_once(user: dict, audit_id: str) -> None:
    """Spend AUDIT_COST for this audit exactly once (re-downloads are free)."""
    if not REQUIRE_AUTH:
        return
    key = (user["id"], audit_id)
    lock = _charge_locks.setdefault(key, asyncio.Lock())
    async with lock:
        if key in _paid:
            return
        try:
            async with httpx.AsyncClient(timeout=10) as hx:
                r = await hx.post(f"{SUPABASE_URL}/rest/v1/rpc/spend_credits",
                                  headers={"apikey": SUPABASE_ANON_KEY,
                                           "Authorization": f"Bearer {user['token']}",
                                           "Content-Type": "application/json"},
                                  json={"p_amount": AUDIT_COST, "p_type": "thesissifu_pro_audit"})
        except httpx.HTTPError:
            raise HTTPException(503, "Could not process payment. Please try again.")
        if r.status_code >= 400:
            if "insufficient_credits" in r.text:
                raise HTTPException(402, f"Not enough credits. A Pro audit costs {AUDIT_COST}.")
            print(f"[ThesisSifu] CHARGE FAILED {r.status_code}: {r.text[:200]}")
            raise HTTPException(502, "Could not process payment. Please try again.")
        _paid.add(key)
    if len(_charge_locks) > 5000:
        _charge_locks.clear()
