"""What a failed Graph operation may say: the status and the error code.

The message text and the address of a Graph error can hold names, addresses
and content, so neither the log nor the reply carries them.

Rows: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008
"""

from __future__ import annotations

import re
from typing import Any

import httpx
from kiota_abstractions.api_error import APIError
from scion_sdk.utilities import get_logger

logger = get_logger(__name__)

#: A Graph error code is one word, such as ``Authorization_RequestDenied``.
_CODE = re.compile(r"[A-Za-z][A-Za-z0-9_.-]{0,99}")


def _body_code(response: httpx.Response) -> Any:
    try:
        return response.json()["error"]["code"]
    except (ValueError, KeyError, TypeError):
        return None


def graph_error_facts(cause: Exception) -> dict[str, Any]:
    """``status`` and ``code`` of one failure, each only when Graph gave it."""
    status: int | None = None
    code: Any = None
    if isinstance(cause, httpx.HTTPStatusError):
        status, code = cause.response.status_code, _body_code(cause.response)
    elif isinstance(cause, APIError):
        status = cause.response_status_code
        code = getattr(getattr(cause, "error", None), "code", None)
    facts: dict[str, Any] = {}
    if status is not None:
        facts["status"] = status
    if isinstance(code, str) and _CODE.fullmatch(code):
        facts["code"] = code
    return facts


def operation_failure(cause: Exception) -> dict[str, Any]:
    """Log one failed operation and give the reply for its caller."""
    facts = graph_error_facts(cause)
    # stacklevel names the operation as the source of the record.
    logger.warning(
        "Graph operation failed: %s status=%s code=%s",
        type(cause).__name__,
        facts.get("status"),
        facts.get("code"),
        stacklevel=2,
    )
    return {"error": "Operation failed", **facts}
