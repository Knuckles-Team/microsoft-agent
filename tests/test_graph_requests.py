"""Every Graph operation sends its request, with every parameter it was given.

The real SDK client runs on a recording transport, so a request that the SDK
cannot build fails here.
"""

from __future__ import annotations

import base64
import inspect
from typing import Any
from uuid import uuid4

import pytest
from _graph_wire import BASE_URL, graph_api

from microsoft_agent.api._graph_requests import UnsupportedGraphParameter
from microsoft_agent.api_client import MicrosoftGraphApi
from microsoft_agent.output_models import GraphReadError

pytestmark = [
    pytest.mark.asyncio,
    pytest.mark.spec("CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006"),
]

_MESSAGE = {"body": {"content": "Hello", "contentType": "text"}}
_ETAG = 'W/"etag-1"'

#: Required input that a plain placeholder does not satisfy.
_INPUT: dict[str, dict[str, Any]] = {
    "create_onenote_page": {"data": {"content": "<html></html>"}},
    "reply_to_channel_message": {"data": _MESSAGE},
    "reply_to_chat_message": {"data": _MESSAGE},
    "send_channel_message": {"data": _MESSAGE},
    "send_chat_message": {"data": _MESSAGE},
    "update_planner_task": {"etag": _ETAG},
    "update_planner_task_details": {"etag": _ETAG},
    "upload_file_content": {
        "data": {"contentBytes": base64.b64encode(b"content").decode()}
    },
}

#: It sends several requests and an upload; test_onenote_sharepoint_print.py has it.
_SEVERAL_REQUESTS = {"submit_print_document"}

#: It answers a refused parameter with an error reply instead of raising.
_ERROR_REPLY = {"get_sharepoint_sites_delta"}

OPERATIONS = sorted(
    name
    for name, _ in inspect.getmembers(MicrosoftGraphApi, inspect.iscoroutinefunction)
    if not name.startswith("_") and name not in {"close", *_SEVERAL_REQUESTS}
)
WITH_PARAMS = [
    name
    for name in OPERATIONS
    if "params" in inspect.signature(getattr(MicrosoftGraphApi, name)).parameters
]


def _arguments(name: str) -> dict[str, Any]:
    """The smallest input of one operation."""
    arguments: dict[str, Any] = {}
    signature = inspect.signature(getattr(MicrosoftGraphApi, name))
    for parameter in list(signature.parameters.values())[1:]:
        if parameter.default is not parameter.empty:
            continue
        kind = str(parameter.annotation)
        arguments[parameter.name] = (
            {}
            if "dict" in kind
            else []
            if "list" in kind
            else 1
            if "int" in kind
            else "x"
        )
    return arguments | _INPUT.get(name, {})


def _is_failure(reply: Any) -> bool:
    return isinstance(reply, dict) and "error" in reply


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006
@pytest.mark.parametrize("name", OPERATIONS)
async def test_every_operation_sends_one_graph_request(name) -> None:
    """The SDK can build the request, and Graph can address it."""
    api, sent = graph_api({"id": "1", "value": []})
    reply = await getattr(api, name)(**_arguments(name))
    assert not _is_failure(reply), reply
    (request,) = sent
    assert str(request.url).startswith(BASE_URL)
    assert "me-token-to-replace" not in str(request.url)


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006
@pytest.mark.parametrize("name", WITH_PARAMS)
async def test_no_operation_drops_a_parameter(name) -> None:
    """A parameter is in the request, or the operation refuses it unsent."""
    for parameter, value in {
        "$select": "id",
        "$filter": "id eq '1'",
        "$top": "5",
        "$count": "true",
        "$unknown": "x",
    }.items():
        api, sent = graph_api({"id": "1", "value": []})
        call = getattr(api, name)(**_arguments(name), params={parameter: value})
        try:
            reply = await call
        except UnsupportedGraphParameter as refusal:
            assert parameter in str(refusal)
            assert sent == []
            continue
        if name in _ERROR_REPLY and _is_failure(reply):
            assert parameter in reply["error"]
            assert sent == []
            continue
        assert not _is_failure(reply), reply
        assert sent[0].url.params[parameter] == value


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006
@pytest.mark.parametrize(
    "name", ["list_users", "list_groups", "list_managed_devices", "list_calendars"]
)
async def test_a_list_read_takes_the_usual_parameters(name) -> None:
    """The refusal is not a way out: these reads must send them."""
    params = {"$select": "id", "$filter": "id eq '1'", "$top": "5"}
    api, sent = graph_api()
    assert await getattr(api, name)(params=params) == {"value": []}
    assert dict(sent[0].url.params) == params


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006
async def test_a_wrong_value_is_refused_before_the_request() -> None:
    """A number or a truth value that cannot be read is named in the refusal."""
    api, sent = graph_api()
    with pytest.raises(UnsupportedGraphParameter, match=r"\$top must be a whole"):
        await api.list_users({"$top": "many"})
    with pytest.raises(UnsupportedGraphParameter, match=r"\$count must be true"):
        await api.list_users({"$count": "maybe"})
    assert sent == []


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006
async def test_a_graph_failure_is_an_error_reply() -> None:
    """A failure status is never reported as success, for a read or a delete."""
    api, sent = graph_api({"error": {"code": "Forbidden"}}, status=403)
    refused = {"error": "Operation failed", "status": 403, "code": "Forbidden"}
    assert await api.list_users() == refused
    assert await api.delete_mail_message("message-1") == refused
    assert len(sent) == 2


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008
@pytest.mark.spec("CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008")
@pytest.mark.parametrize("name", OPERATIONS)
async def test_a_failed_operation_says_why_and_nothing_private(
    name, capfd, caplog
) -> None:
    """Status and code reach the caller; no text of Graph and no stdout line."""
    private = f"mailbox-{uuid4().hex}"
    error = {"code": "ErrorAccessDenied", "message": f"{private} is not allowed"}
    api, sent = graph_api({"error": error}, status=403)
    with caplog.at_level("INFO", logger="microsoft_agent"):
        try:
            said = str(await getattr(api, name)(**_arguments(name)))
        except GraphReadError as failure:
            said = str(failure)
    assert len(sent) == 1
    assert "403" in said
    assert "ErrorAccessDenied" in said
    captured = capfd.readouterr()
    assert captured.out == ""
    assert private not in said + captured.err + caplog.text
    assert BASE_URL not in said + captured.err + caplog.text


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008
@pytest.mark.spec("CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008")
@pytest.mark.parametrize(
    "error", [{"code": "a sentence with user@example.com"}, {"code": 7}, "text", None]
)
async def test_a_code_that_is_no_code_is_left_out(error) -> None:
    """Only a single word counts as a code, so no text can pass as one."""
    api, _ = graph_api({"error": error}, status=500)
    assert await api.list_users() == {"error": "Operation failed", "status": 500}


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008
@pytest.mark.spec("CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008")
@pytest.mark.parametrize("name", OPERATIONS)
async def test_no_operation_writes_to_stdout(name, capfd) -> None:
    """Standard output belongs to the MCP messages of a stdio server."""
    api, _ = graph_api({"id": "1", "value": []})
    await getattr(api, name)(**_arguments(name))
    assert capfd.readouterr().out == ""
