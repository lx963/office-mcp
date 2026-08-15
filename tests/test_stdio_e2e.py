from __future__ import annotations

import sys

import pytest
from mcp import Client, StdioServerParameters
from mcp.client.stdio import stdio_client


@pytest.mark.asyncio
async def test_cli_server_lists_tools_over_real_stdio() -> None:
    parameters = StdioServerParameters(
        command=sys.executable,
        args=["-m", "office_mcp", "serve"],
    )
    async with Client(stdio_client(parameters), read_timeout_seconds=15) as client:
        result = await client.list_tools()

    names = {tool.name for tool in result.tools}
    assert "word_status" in names
    assert "word_apply_edits" in names
    assert "word_export_pdf" in names
    assert "powerpoint_status" in names
    assert "powerpoint_apply_edits" in names
    assert "powerpoint_export_pdf" in names
