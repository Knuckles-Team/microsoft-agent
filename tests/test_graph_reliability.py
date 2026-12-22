"""Focused regression tests for Microsoft Graph tool and wrapper boundaries."""

from unittest.mock import AsyncMock, MagicMock

import pytest
from _graph_wire import graph_api

from microsoft_agent.api_client import MicrosoftGraphApi


def _api_with_client(client: MagicMock) -> MicrosoftGraphApi:
    api = object.__new__(MicrosoftGraphApi)
    api.client = client
    return api


def _native_response(payload: dict | None = None) -> MagicMock:
    response = MagicMock()
    response.raise_for_status = MagicMock()
    response.json.return_value = payload or {"value": []}
    return response


@pytest.mark.asyncio
async def test_get_me_accepts_and_applies_query_params() -> None:
    api, sent = graph_api({"id": "user-1"})
    params = {"$select": "id,displayName", "$expand": "manager"}

    assert await api.get_me(params=params) == {"id": "user-1"}

    assert sent[0].url.path == "/v1.0/me"
    assert dict(sent[0].url.params) == params


@pytest.mark.asyncio
async def test_sharepoint_wrappers_call_generated_request_builders() -> None:
    api, sent = graph_api()
    empty: dict = {"value": []}

    drive = {"$select": "id,name"}
    assert await api.get_site_drive_by_id("site-1", "drive-1", drive) == empty
    items = {"$top": "5", "$count": "true"}
    assert await api.list_site_items("site-1", items) == empty
    item = {"$expand": "parentReference"}
    assert await api.get_site_item("site-1", "item-1", item) == empty

    assert [(r.url.path, dict(r.url.params)) for r in sent] == [
        ("/v1.0/sites/site-1/drives/drive-1", drive),
        ("/v1.0/sites/site-1/items", items),
        ("/v1.0/sites/site-1/items/item-1", item),
    ]


@pytest.mark.asyncio
async def test_onenote_notebooks_wrapper_applies_collection_params() -> None:
    api, sent = graph_api()
    params = {"$select": "id,displayName", "$top": "10"}

    assert await api.list_onenote_notebooks(params) == {"value": []}

    assert sent[0].url.path == "/v1.0/me/onenote/notebooks"
    assert dict(sent[0].url.params) == params


@pytest.mark.asyncio
async def test_excel_chart_format_and_range_use_the_addressed_worksheet() -> None:
    from msgraph.generated.drives.item.items.item.workbook.worksheets.item.charts.add.add_post_request_body import (
        AddPostRequestBody,
    )
    from msgraph.generated.models.workbook_range_format import WorkbookRangeFormat

    response = _native_response({"id": "result-1"})
    client = MagicMock()
    worksheet = client.drives.by_drive_id.return_value.items.by_drive_item_id.return_value.workbook.worksheets.by_workbook_worksheet_id.return_value
    worksheet.charts.add.post = AsyncMock(return_value=response)
    addressed_range = worksheet.range_with_address.return_value
    addressed_range.format.patch = AsyncMock(return_value=response)
    addressed_range.get = AsyncMock(return_value=response)
    api = _api_with_client(client)

    chart_result = await api.create_excel_chart(
        "drive-1",
        "item-1",
        "sheet-1",
        {"type": "ColumnStacked", "sourceData": "A1:B2", "seriesBy": "Auto"},
    )
    format_result = await api.format_excel_range(
        "drive-1",
        "item-1",
        "sheet-1",
        "A1:B2",
        {"columnWidth": 135, "wrapText": False},
    )
    range_result = await api.get_excel_range("drive-1", "item-1", "sheet-1", "A1:B2")

    assert chart_result == {"id": "result-1"}
    assert format_result == {"id": "result-1"}
    assert range_result == {"id": "result-1"}
    chart_awaited = worksheet.charts.add.post.await_args
    assert chart_awaited is not None
    chart_body = chart_awaited.args[0]
    assert isinstance(chart_body, AddPostRequestBody)
    assert chart_body.type == "ColumnStacked"
    assert chart_body.series_by == "Auto"
    assert chart_body.additional_data["sourceData"] == "A1:B2"
    worksheet.range_with_address.assert_any_call("A1:B2")
    format_awaited = addressed_range.format.patch.await_args
    assert format_awaited is not None
    format_body = format_awaited.args[0]
    assert isinstance(format_body, WorkbookRangeFormat)
    assert format_body.column_width == 135
    assert format_body.wrap_text is False


@pytest.mark.asyncio
async def test_sort_excel_range_posts_to_apply_endpoint() -> None:
    response_adapter = MagicMock()
    response_adapter.send_no_response_content_async = AsyncMock(return_value=None)
    writer = response_adapter.get_serialization_writer_factory.return_value.get_serialization_writer.return_value
    writer.get_serialized_content.return_value = b"{}"

    client = MagicMock()
    worksheet = client.drives.by_drive_id.return_value.items.by_drive_item_id.return_value.workbook.worksheets.by_workbook_worksheet_id.return_value
    sort_builder = worksheet.range_with_address.return_value.sort
    sort_builder.url_template = (
        "{+baseurl}/drives/{drive%2Did}/items/{driveItem%2Did}/workbook/"
        "worksheets/{workbookWorksheet%2Did}/range(address='{address}')/sort"
        "{?%24expand,%24select}"
    )
    sort_builder.path_parameters = {
        "drive%2Did": "drive-1",
        "driveItem%2Did": "item-1",
        "workbookWorksheet%2Did": "sheet-1",
        "address": "A1:C10",
    }
    sort_builder.request_adapter = response_adapter
    api = _api_with_client(client)

    result = await api.sort_excel_range(
        "drive-1",
        "item-1",
        "sheet-1",
        "A1:C10",
        {
            "fields": [{"key": 0, "ascending": True}],
            "hasHeaders": True,
            "orientation": "Rows",
        },
        {"Workbook-Session-Id": "session-1"},
    )

    assert result == {"status": "success"}
    send_awaited = response_adapter.send_no_response_content_async.await_args
    assert send_awaited is not None
    request_info = send_awaited.args[0]
    assert request_info.url_template.endswith("/sort/apply")
    assert request_info.headers.get("Workbook-Session-Id") == {"session-1"}
    request_body = writer.write_object_value.call_args.args[1]
    assert request_body.fields[0].key == 0
    assert request_body.fields[0].ascending is True
    assert request_body.additional_data == {
        "hasHeaders": True,
        "orientation": "Rows",
    }


@pytest.mark.asyncio
async def test_list_excel_worksheets_uses_valid_request_configuration() -> None:
    api, sent = graph_api()
    params = {"$select": "id,name", "Workbook-Session-Id": "session-1"}

    assert await api.list_excel_worksheets("drive-1", "item-1", params) == {"value": []}

    assert sent[0].url.path == "/v1.0/drives/drive-1/items/item-1/workbook/worksheets"
    assert dict(sent[0].url.params) == {"$select": "id,name"}
    assert sent[0].headers["Workbook-Session-Id"] == "session-1"


@pytest.mark.spec("CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R001")
def test_excel_operations_are_served_as_typed_tools_with_required_inputs() -> None:
    from _served import served_tools as _served_tools

    tools = {tool.name: tool for tool in _served_tools()}

    for name in (
        "microsoft_list_users",
        "microsoft_list_excel_worksheets",
        "microsoft_format_excel_range",
        "microsoft_sort_excel_range",
    ):
        assert name in tools
    schema = tools["microsoft_format_excel_range"].inputSchema
    assert {"drive_id", "item_id", "worksheet_id", "address"} <= set(schema["required"])
