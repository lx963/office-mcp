from __future__ import annotations

import pytest

from office_mcp.server import mcp


@pytest.mark.asyncio
async def test_server_exposes_expected_tools() -> None:
    tools = await mcp.list_tools()
    by_name = {tool.name: tool for tool in tools}

    assert set(by_name) == {
        "word_status",
        "word_list_documents",
        "word_open_document",
        "word_create_document",
        "word_read_document",
        "word_find",
        "word_apply_edits",
        "word_save_document",
        "word_export_pdf",
        "word_close_document",
        "word_undo_last_batch",
        "powerpoint_status",
        "powerpoint_list_presentations",
        "powerpoint_open_presentation",
        "powerpoint_create_presentation",
        "powerpoint_read_presentation",
        "powerpoint_inspect_design",
        "powerpoint_find",
        "powerpoint_apply_edits",
        "powerpoint_render_slides",
        "powerpoint_save_presentation",
        "powerpoint_export_pdf",
        "powerpoint_close_presentation",
    }
    assert by_name["word_status"].annotations.read_only_hint is True
    assert by_name["word_save_document"].annotations.destructive_hint is True
    assert "snapshot_token" in by_name["word_apply_edits"].input_schema["properties"]
    assert "snapshot_token" not in by_name["word_apply_edits"].input_schema.get(
        "required", []
    )
    assert "snapshot_token" not in by_name["word_undo_last_batch"].input_schema.get(
        "required", []
    )
    assert by_name["powerpoint_status"].annotations.read_only_hint is True
    assert by_name["powerpoint_apply_edits"].annotations.destructive_hint is True
    assert "snapshot_token" in by_name["powerpoint_apply_edits"].input_schema["properties"]
    assert "snapshot_token" in by_name["powerpoint_apply_edits"].input_schema["required"]
    edit_schema = by_name["powerpoint_apply_edits"].input_schema["properties"]["edits"]
    assert "items" in edit_schema
