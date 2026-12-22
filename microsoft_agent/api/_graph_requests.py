"""Build the requests of the Microsoft Graph client.

Rows: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006
"""

from __future__ import annotations

from dataclasses import fields, is_dataclass
from typing import Any, Literal
from urllib.parse import unquote

import httpx
from kiota_abstractions.base_request_configuration import RequestConfiguration
from kiota_abstractions.native_response_handler import NativeResponseHandler
from kiota_http.middleware.options import ResponseHandlerOption
from msgraph.graph_request_adapter import GraphRequestAdapter

#: ``params`` entries that Graph reads as request headers.
HEADER_PARAMS = {
    name.lower(): name
    for name in (
        "Accept-Language",
        "ConsistencyLevel",
        "Prefer",
        "Workbook-Session-Id",
    )
}

#: The SDK addresses the signed-in user by this path until the request is sent.
_ME_PATH = "/users/me-token-to-replace"

Verb = Literal["Get", "Post", "Patch", "Put", "Delete"]


class UnsupportedGraphParameter(ValueError):
    """A ``params`` entry that this Graph operation does not take."""


def _query_parameters(builder: Any, verb: Verb) -> Any | None:
    """The query parameters the SDK declares for one operation, all unset."""
    suffix = f"RequestBuilder{verb}QueryParameters"
    for name, value in vars(type(builder)).items():
        if name.endswith(suffix) and is_dataclass(value):
            return value()
    return None


def _typed(annotation: str, name: str, value: Any) -> Any:
    """Convert one text value to the type the SDK declares."""
    if "bool" in annotation:
        if str(value).lower() not in {"true", "false"}:
            raise UnsupportedGraphParameter(f"{name} must be true or false")
        return str(value).lower() == "true"
    if "int" in annotation:
        try:
            return int(value)
        except (TypeError, ValueError):
            raise UnsupportedGraphParameter(f"{name} must be a whole number") from None
    if "list" in annotation:
        return list(value) if isinstance(value, list) else str(value).split(",")
    return str(value)


def request_configuration(
    builder: Any,
    params: dict[str, Any] | None = None,
    verb: Verb = "Get",
    *,
    native: bool = True,
) -> RequestConfiguration[Any]:
    """The configuration of one Graph request, with every entry of ``params``.

    An entry is a query parameter of the operation under its Graph name, such as
    ``$select`` or ``startDateTime``, or one of :data:`HEADER_PARAMS`. An entry
    that the operation does not take is refused, so it is never dropped in
    silence. The reply is the native HTTP response unless ``native`` is false: then
    the SDK reads the reply and raises on a failure status.
    """
    configuration: RequestConfiguration[Any] = RequestConfiguration(
        options=[ResponseHandlerOption(NativeResponseHandler())] if native else []
    )
    query = _query_parameters(builder, verb)
    known = (
        {unquote(query.get_query_parameter(f.name)): f for f in fields(query)}
        if query is not None and hasattr(query, "get_query_parameter")
        else {f.name: f for f in fields(query)}
        if query is not None
        else {}
    )
    for name, value in (params or {}).items():
        if value is None:
            continue
        if header := HEADER_PARAMS.get(name.lower()):
            configuration.headers.add(header, str(value))
        elif field := known.get(name):
            setattr(query, field.name, _typed(str(field.type), name, value))
        else:
            allowed = ", ".join(sorted(known)) or "none"
            raise UnsupportedGraphParameter(
                f"{name} is not a parameter of this operation; it takes: {allowed}"
            )
    configuration.query_parameters = query
    return configuration


class SignedInUserAdapter(GraphRequestAdapter):
    """The Graph adapter for an HTTP client without the SDK middleware.

    That middleware would turn the placeholder of ``client.me`` into ``/me``.
    The connector brings its own HTTP client, so the adapter does it.
    """

    def get_request_from_request_information(
        self, request_info: Any, *args: Any, **kwargs: Any
    ) -> httpx.Request:
        request = super().get_request_from_request_information(
            request_info, *args, **kwargs
        )
        url = str(request.url)
        if _ME_PATH in url:
            request.url = httpx.URL(url.replace(_ME_PATH, "/me", 1))
        return request
