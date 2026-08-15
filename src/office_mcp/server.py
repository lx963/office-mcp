"""MCP v2 tool surface for Microsoft Word."""

from __future__ import annotations

import logging
from typing import Any

from mcp.server import MCPServer
from mcp.types import ToolAnnotations

from .errors import OfficeMCPError
from .models import (
    ApplyEditsResult,
    CloseResult,
    DocumentList,
    DocumentRef,
    DocumentSnapshot,
    EditOperation,
    ExportResult,
    FindResult,
    SaveResult,
    UndoResult,
    WordStatus,
)
from .word_service import WordService

LOGGER = logging.getLogger(__name__)

mcp = MCPServer(
    "office-word",
    instructions=(
        "Control the user's local Microsoft Word application. Read a document before editing it, "
        "pass the returned snapshot_token to word_apply_edits, use dry_run for destructive edits, "
        "and never claim a file was saved unless word_save_document succeeded. Paths must be "
        "explicit absolute local Windows paths."
    ),
)
service = WordService()

READ_ONLY = ToolAnnotations(
    readOnlyHint=True,
    destructiveHint=False,
    idempotentHint=True,
    openWorldHint=False,
)
WRITE_UNDOABLE = ToolAnnotations(
    readOnlyHint=False,
    destructiveHint=False,
    idempotentHint=False,
    openWorldHint=False,
)
WRITE_DESTRUCTIVE = ToolAnnotations(
    readOnlyHint=False,
    destructiveHint=True,
    idempotentHint=False,
    openWorldHint=False,
)


async def _call(method: str, /, **kwargs: Any) -> Any:
    try:
        return await service.call(method, **kwargs)
    except OfficeMCPError as exc:
        # Only domain-safe messages cross the protocol boundary. The SDK turns
        # this into a tool error that the model can inspect and recover from.
        raise ValueError(str(exc)) from exc


@mcp.tool(
    name="word_status",
    title="Check Microsoft Word",
    description="Check Word installation, COM registration, running state, and active document.",
    annotations=READ_ONLY,
)
async def word_status() -> WordStatus:
    return await _call("status")


@mcp.tool(
    name="word_list_documents",
    title="List open Word documents",
    description="List documents in the attached Word instance and return session document IDs.",
    annotations=READ_ONLY,
)
async def word_list_documents() -> DocumentList:
    return await _call("list_documents")


@mcp.tool(
    name="word_open_document",
    title="Open a Word document",
    description=(
        "Open an explicitly supplied absolute local path with macros disabled. "
        "Reuses the document if it is already open."
    ),
    annotations=WRITE_UNDOABLE,
)
async def word_open_document(path: str, read_only: bool = False) -> DocumentRef:
    return await _call("open_document", path=path, read_only=read_only)


@mcp.tool(
    name="word_create_document",
    title="Create a Word document",
    description="Create a visible unsaved Word document, optionally from an absolute template path.",
    annotations=WRITE_UNDOABLE,
)
async def word_create_document(template_path: str | None = None) -> DocumentRef:
    return await _call("create_document", template_path=template_path)


@mcp.tool(
    name="word_read_document",
    title="Read Word document structure",
    description=(
        "Read a document as paginated logical blocks. Use next_cursor to continue. "
        "Supported include categories: paragraphs, tables, images, sections, "
        "headers_footers, notes, fields, toc."
    ),
    annotations=READ_ONLY,
)
async def word_read_document(
    document_id: str = "active",
    cursor: str | None = None,
    limit: int = 50,
    include: list[str] | None = None,
) -> DocumentSnapshot:
    return await _call(
        "read_document",
        document_id=document_id,
        cursor=cursor,
        limit=limit,
        include=include,
    )


@mcp.tool(
    name="word_find",
    title="Find text in Word",
    description="Find text in the main document story and return guarded range locators.",
    annotations=READ_ONLY,
)
async def word_find(
    query: str,
    document_id: str = "active",
    match_case: bool = False,
    whole_word: bool = False,
    wildcards: bool = False,
    cursor: str | None = None,
    limit: int = 50,
) -> FindResult:
    return await _call(
        "find",
        document_id=document_id,
        query=query,
        match_case=match_case,
        whole_word=whole_word,
        wildcards=wildcards,
        cursor=cursor,
        limit=limit,
    )


@mcp.tool(
    name="word_apply_edits",
    title="Apply a Word edit batch",
    description=(
        "Validate and apply up to 100 typed Word edits as one undo record. "
        "The snapshot_token must come from the latest document result. Deletion and replacement "
        "require confirm_destructive=true; dry_run previews without mutation."
    ),
    annotations=WRITE_UNDOABLE,
)
async def word_apply_edits(
    snapshot_token: str,
    edits: list[EditOperation],
    document_id: str = "active",
    dry_run: bool = False,
    confirm_destructive: bool = False,
) -> ApplyEditsResult:
    return await _call(
        "apply_edits",
        document_id=document_id,
        snapshot_token=snapshot_token,
        edits=edits,
        dry_run=dry_run,
        confirm_destructive=confirm_destructive,
    )


@mcp.tool(
    name="word_save_document",
    title="Save a Word document",
    description=(
        "Save as DOCX, DOCM, DOC, or RTF. Existing files, including the document's current file, "
        "require confirm_overwrite=true."
    ),
    annotations=WRITE_DESTRUCTIVE,
)
async def word_save_document(
    document_id: str = "active",
    path: str | None = None,
    confirm_overwrite: bool = False,
) -> SaveResult:
    return await _call(
        "save_document",
        document_id=document_id,
        path=path,
        confirm_overwrite=confirm_overwrite,
    )


@mcp.tool(
    name="word_export_pdf",
    title="Export Word document to PDF",
    description="Export to an absolute local PDF path. Existing output requires confirmation.",
    annotations=WRITE_DESTRUCTIVE,
)
async def word_export_pdf(
    output_path: str,
    document_id: str = "active",
    confirm_overwrite: bool = False,
) -> ExportResult:
    return await _call(
        "export_pdf",
        document_id=document_id,
        output_path=output_path,
        confirm_overwrite=confirm_overwrite,
    )


@mcp.tool(
    name="word_close_document",
    title="Close a Word document",
    description=(
        "Close a document. disposition is require_clean, save, or discard. "
        "Saving or discarding unsaved changes requires confirm_destructive=true."
    ),
    annotations=WRITE_DESTRUCTIVE,
)
async def word_close_document(
    document_id: str = "active",
    disposition: str = "require_clean",
    confirm_destructive: bool = False,
) -> CloseResult:
    return await _call(
        "close_document",
        document_id=document_id,
        disposition=disposition,
        confirm_destructive=confirm_destructive,
    )


@mcp.tool(
    name="word_undo_last_batch",
    title="Undo the last Office MCP batch",
    description=(
        "Undo only the most recent Office MCP batch when both its batch ID and post-edit "
        "snapshot token still match. Refuses to undo after intervening user edits."
    ),
    annotations=WRITE_UNDOABLE,
)
async def word_undo_last_batch(
    batch_id: str,
    snapshot_token: str,
    document_id: str = "active",
) -> UndoResult:
    return await _call(
        "undo_last_batch",
        document_id=document_id,
        batch_id=batch_id,
        snapshot_token=snapshot_token,
    )


def run_stdio() -> None:
    mcp.run(transport="stdio")

