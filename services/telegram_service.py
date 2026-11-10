"""
services.telegram_service — Telegram Bot API Client
=====================================================
Low-level HTTP integration with the Telegram Bot API via ``requests``.
No ``python-telegram-bot`` dependency — raw HTTP for maximum control.

Bot token is **never** stored; it is read from ``os.environ`` at call
time using the env-key name from the database config.

Verification levels::

    0 — unverified
    1 — bot token valid  (getMe)
    2 — chat access OK   (getChat)
    3 — posting OK       (sendMessage + deleteMessage)
"""

import json
import logging
import os
import time
from typing import Any

import requests

log = logging.getLogger("eduseva.telegram")

API_BASE = "https://api.telegram.org/bot{token}"
REQUEST_TIMEOUT = 30  # seconds


# ═══════════════════════════════════════════════════════════════════
#  PUBLIC API
# ═══════════════════════════════════════════════════════════════════

def get_bot_token(env_key: str = "TELEGRAM_BOT_TOKEN") -> str | None:
    """Read bot token from environment. Returns None if unset."""
    return os.environ.get(env_key)


def get_bot_info(bot_token: str) -> dict[str, Any]:
    """Call ``getMe`` — return bot metadata or error dict."""
    return _api_call(bot_token, "getMe")


def validate_bot_token(bot_token: str) -> dict[str, Any]:
    """Quick token validity check.

    Returns ``{"valid": True, "bot_username": "...", ...}`` on success.
    """
    resp = get_bot_info(bot_token)
    if resp.get("ok"):
        user = resp.get("result", {})
        return {
            "valid": True,
            "bot_username": user.get("username", ""),
            "bot_id": user.get("id"),
            "first_name": user.get("first_name", ""),
        }
    return {"valid": False, "error": resp.get("error", "Unknown error")}


def verify_target(chat_id: str, bot_token: str) -> dict[str, Any]:
    """Multi-step target verification (levels 0 → 3).

    Returns
    -------
    dict
        ``{"verification_status": 0-3,
           "verification_message": str,
           "chat_title": str | None,
           "chat_type": str | None}``
    """
    result = {
        "verification_status": 0,
        "verification_message": "",
        "chat_title": None,
        "chat_type": None,
    }

    # ── Level 1: Token validity ────────────────────────────────
    token_check = validate_bot_token(bot_token)
    if not token_check.get("valid"):
        result["verification_message"] = f"❌ Level 1 failed: {token_check.get('error', 'Invalid token')}"
        return result

    bot_name = token_check.get("bot_username", "Bot")
    result["verification_status"] = 1
    result["verification_message"] = f"✓ Level 1: Token valid ({bot_name})"

    # ── Level 2: Chat access ──────────────────────────────────
    chat_resp = _api_call(bot_token, "getChat", {"chat_id": chat_id})
    if not chat_resp.get("ok"):
        err = chat_resp.get("error", "Cannot access chat")
        result["verification_message"] += f"\n❌ Level 2 failed: {err}"
        return result

    chat_data = chat_resp.get("result", {})
    result["chat_title"] = chat_data.get("title", "")
    result["chat_type"] = chat_data.get("type", "")
    result["verification_status"] = 2
    result["verification_message"] += (
        f"\n✓ Level 2: Access OK — '{result['chat_title']}' ({result['chat_type']})"
    )

    # ── Level 3: Post capability ──────────────────────────────
    test_msg = "✅ EduSeva Bot connected successfully! This message will be deleted."
    send_resp = _api_call(bot_token, "sendMessage", {
        "chat_id": chat_id,
        "text": test_msg,
    })
    if not send_resp.get("ok"):
        err = send_resp.get("error", "Cannot send messages")
        result["verification_message"] += f"\n❌ Level 3 failed: {err}"
        return result

    msg_id = send_resp.get("result", {}).get("message_id")

    # Try to delete the test message (best-effort)
    if msg_id:
        time.sleep(0.5)
        _api_call(bot_token, "deleteMessage", {
            "chat_id": chat_id,
            "message_id": msg_id,
        })

    result["verification_status"] = 3
    result["verification_message"] += (
        f"\n✅ Level 3: Post OK — Bot '{bot_name}' can post to "
        f"'{result['chat_title']}' ({result['chat_type']})"
    )

    return result


def send_quiz_poll(
    chat_id: str,
    question: str,
    options: list[str],
    correct_option_id: int,
    bot_token: str,
) -> dict[str, Any]:
    """Send a quiz poll to a Telegram chat.

    Parameters
    ----------
    chat_id : str
        Target chat ID.
    question : str
        Poll question text (max 300 chars).
    options : list[str]
        Exactly 4 option strings (each max 100 chars).
    correct_option_id : int
        Zero-based index of the correct option (0-3).
    bot_token : str
        Telegram bot token.

    Returns
    -------
    dict
        ``{"ok": True, "message_id": str, "poll_id": str}`` on success,
        ``{"ok": False, "error": str, "http_status": int}`` on failure.
    """
    # Pre-flight validation
    if len(options) != 4:
        return {"ok": False, "error": f"Expected 4 options, got {len(options)}", "http_status": 0}
    if correct_option_id not in (0, 1, 2, 3):
        return {"ok": False, "error": f"correct_option_id must be 0-3, got {correct_option_id}", "http_status": 0}
    if len(question) > MAX_QUESTION_LEN:
        return {"ok": False, "error": f"Question too long ({len(question)} > {MAX_QUESTION_LEN})", "http_status": 0}
    for i, opt in enumerate(options):
        if len(opt) > MAX_OPTION_LEN:
            return {"ok": False, "error": f"Option {i} too long ({len(opt)} > {MAX_OPTION_LEN})", "http_status": 0}

    resp = _api_call(bot_token, "sendPoll", {
        "chat_id": chat_id,
        "question": question,
        "options": json.dumps(options, ensure_ascii=False),
        "type": "quiz",
        "correct_option_id": correct_option_id,
        "is_anonymous": True,
        "allows_multiple_answers": False,
    })

    if resp.get("ok"):
        poll_result = resp.get("result", {})
        return {
            "ok": True,
            "message_id": str(poll_result.get("message_id", "")),
            "poll_id": str(poll_result.get("poll", {}).get("id", "")),
            "raw_response": json.dumps(poll_result, ensure_ascii=False),
        }

    return {
        "ok": False,
        "error": resp.get("error", "Unknown Telegram error"),
        "http_status": resp.get("http_status", 0),
        "raw_response": resp.get("raw_response", ""),
        "retry_after": resp.get("retry_after"),
    }


# ── Telegram limits (used by parser too) ──────────────────────────
MAX_QUESTION_LEN = 300
MAX_OPTION_LEN = 100


# ═══════════════════════════════════════════════════════════════════
#  INTERNAL HELPERS
# ═══════════════════════════════════════════════════════════════════

def _api_call(
    bot_token: str,
    method: str,
    data: dict | None = None,
) -> dict[str, Any]:
    """Make a single Telegram Bot API call.

    Returns a normalised dict: ``{"ok": bool, "result": ..., "error": ...}``.
    Never raises exceptions.
    """
    url = f"{API_BASE.format(token=bot_token)}/{method}"
    try:
        resp = requests.post(url, data=data, timeout=REQUEST_TIMEOUT)
        body = resp.json()

        if body.get("ok"):
            return {"ok": True, "result": body.get("result")}

        error_msg = body.get("description", "Unknown error")
        log.warning("[Telegram] %s failed: %s (HTTP %s)", method, error_msg, resp.status_code)
        return {
            "ok": False,
            "error": error_msg,
            "http_status": resp.status_code,
            "raw_response": json.dumps(body, ensure_ascii=False),
            "retry_after": body.get("parameters", {}).get("retry_after"),
        }

    except requests.exceptions.Timeout:
        log.error("[Telegram] %s timed out after %ss", method, REQUEST_TIMEOUT)
        return {"ok": False, "error": "Request timed out", "http_status": 0}

    except requests.exceptions.ConnectionError as e:
        log.error("[Telegram] %s connection error: %s", method, e)
        return {"ok": False, "error": f"Connection error: {e}", "http_status": 0}

    except Exception as e:
        log.error("[Telegram] %s unexpected error: %s", method, e)
        return {"ok": False, "error": str(e), "http_status": 0}
