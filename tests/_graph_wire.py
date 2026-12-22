"""Shared helper: the real Graph SDK client on a transport that records requests."""

from __future__ import annotations

from typing import Any

import httpx
from kiota_abstractions.authentication import AnonymousAuthenticationProvider
from msgraph import GraphServiceClient

from microsoft_agent.api._graph_requests import SignedInUserAdapter
from microsoft_agent.api_client import MicrosoftGraphApi

BASE_URL = "https://graph.microsoft.com/v1.0"


def graph_client(
    payload: dict[str, Any] | None = None, status: int = 200
) -> tuple[GraphServiceClient, list[httpx.Request]]:
    """A real SDK client, built as the connector builds it, and what it sends."""
    sent: list[httpx.Request] = []

    def answer(request: httpx.Request) -> httpx.Response:
        sent.append(request)
        body = {"value": []} if payload is None else payload
        return httpx.Response(status, json=body, request=request)

    adapter = SignedInUserAdapter(
        AnonymousAuthenticationProvider(),
        client=httpx.AsyncClient(transport=httpx.MockTransport(answer)),
    )
    adapter.base_url = BASE_URL
    return GraphServiceClient(request_adapter=adapter), sent


def graph_api(
    payload: dict[str, Any] | None = None, status: int = 200
) -> tuple[MicrosoftGraphApi, list[httpx.Request]]:
    """The connector's Graph client on the recording transport."""
    api = object.__new__(MicrosoftGraphApi)
    api.client, sent = graph_client(payload, status)
    return api, sent
