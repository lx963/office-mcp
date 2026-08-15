"""MCP v2 tool surface for WPS Writer, Microsoft Word, and PowerPoint."""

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
from .powerpoint_models import (
    DesignSnapshot,
    PowerPointApplyEditsResult,
    PowerPointEditOperation,
    PowerPointFindResult,
    PowerPointStatus,
    PresentationCloseResult,
    PresentationExportResult,
    PresentationList,
    PresentationRef,
    PresentationSaveResult,
    PresentationSnapshot,
    RenderSlidesResult,
)
from .powerpoint_service import PowerPointService
from .word_service import WordService

LOGGER = logging.getLogger(__name__)

mcp = MCPServer(
    "office-mcp",
    instructions=(
        "Control the user's local WPS Writer, Microsoft Word, and PowerPoint applications. Read a "
        "document or presentation before editing it. Word/WPS remembers the latest acknowledged "
        "snapshot for chained edits in the current MCP session; PowerPoint requires the latest "
        "snapshot_token. Use dry_run and explicit destructive confirmation where required. Never "
        "claim an output was saved unless the matching save, export, or render tool succeeded. "
        "Paths must be explicit absolute local Windows paths."
    ),
)
service = WordService()
powerpoint_service = PowerPointService()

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


async def _call_powerpoint(method: str, /, **kwargs: Any) -> Any:
    try:
        return await powerpoint_service.call(method, **kwargs)
    except OfficeMCPError as exc:
        raise ValueError(str(exc)) from exc


@mcp.tool(
    name="word_status",
    title="Check Word or WPS Writer",
    description=(
        "Check WPS Writer and Microsoft Word COM registration, selected provider, running state, "
        "and active document. WPS Writer has priority when both providers are installed."
    ),
    annotations=READ_ONLY,
)
async def word_status() -> WordStatus:
    return await _call("status")


@mcp.tool(
    name="word_list_documents",
    title="List open Word-compatible documents",
    description="List documents in the selected Writer instance and return session document IDs.",
    annotations=READ_ONLY,
)
async def word_list_documents() -> DocumentList:
    return await _call("list_documents")


@mcp.tool(
    name="word_open_document",
    title="Open a Word-compatible document",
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
    title="Create a Word-compatible document",
    description="Create a visible unsaved document, optionally from an absolute template path.",
    annotations=WRITE_UNDOABLE,
)
async def word_create_document(template_path: str | None = None) -> DocumentRef:
    return await _call("create_document", template_path=template_path)


@mcp.tool(
    name="word_read_document",
    title="Read Word-compatible document structure",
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
    title="Find text in a Word-compatible document",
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
    title="Apply a Word-compatible edit batch",
    description=(
        "Validate and apply up to 100 typed Word edits as one undo record. "
        "snapshot_token may be omitted after this MCP session has acknowledged the document through "
        "open, create, read, find, or a successful write. External changes still require a fresh "
        "read or an explicit latest token. Deletion and replacement require "
        "confirm_destructive=true; dry_run previews without mutation."
    ),
    annotations=WRITE_UNDOABLE,
)
async def word_apply_edits(
    edits: list[EditOperation],
    snapshot_token: str | None = None,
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
    title="Save a Word-compatible document",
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
    title="Export Word-compatible document to PDF",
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
    title="Close a Word-compatible document",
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
        "snapshot still match. snapshot_token may be omitted when the session baseline is current. "
        "Refuses to undo after intervening user edits."
    ),
    annotations=WRITE_UNDOABLE,
)
async def word_undo_last_batch(
    batch_id: str,
    snapshot_token: str | None = None,
    document_id: str = "active",
) -> UndoResult:
    return await _call(
        "undo_last_batch",
        document_id=document_id,
        batch_id=batch_id,
        snapshot_token=snapshot_token,
    )


@mcp.tool(
    name="powerpoint_status",
    title="Check Microsoft PowerPoint",
    description="Check PowerPoint and Excel registration, running state, version, and capabilities.",
    annotations=READ_ONLY,
)
async def powerpoint_status() -> PowerPointStatus:
    return await _call_powerpoint("status")


@mcp.tool(
    name="powerpoint_list_presentations",
    title="List open PowerPoint presentations",
    description="List presentations in the attached PowerPoint instance with stable session IDs.",
    annotations=READ_ONLY,
)
async def powerpoint_list_presentations() -> PresentationList:
    return await _call_powerpoint("list_presentations")


@mcp.tool(
    name="powerpoint_open_presentation",
    title="Open a PowerPoint presentation",
    description="Open an absolute local PowerPoint path with automation macros disabled.",
    annotations=WRITE_UNDOABLE,
)
async def powerpoint_open_presentation(path: str, read_only: bool = False) -> PresentationRef:
    return await _call_powerpoint("open_presentation", path=path, read_only=read_only)


@mcp.tool(
    name="powerpoint_create_presentation",
    title="Create a PowerPoint presentation",
    description="Create a visible blank 16:9 presentation or a new presentation from a template.",
    annotations=WRITE_UNDOABLE,
)
async def powerpoint_create_presentation(template_path: str | None = None) -> PresentationRef:
    return await _call_powerpoint("create_presentation", template_path=template_path)


@mcp.tool(
    name="powerpoint_read_presentation",
    title="Read PowerPoint presentation structure",
    description=(
        "Read paginated slides and their shapes, text, tables, charts, notes, transitions, and "
        "animations. The result includes the snapshot token required for editing."
    ),
    annotations=READ_ONLY,
)
async def powerpoint_read_presentation(
    presentation_id: str = "active",
    cursor: str | None = None,
    limit: int = 20,
    include: list[str] | None = None,
) -> PresentationSnapshot:
    return await _call_powerpoint(
        "read_presentation",
        presentation_id=presentation_id,
        cursor=cursor,
        limit=limit,
        include=include,
    )


@mcp.tool(
    name="powerpoint_inspect_design",
    title="Inspect PowerPoint masters and layouts",
    description="Inspect designs, slide masters, custom layouts, and their editable shapes.",
    annotations=READ_ONLY,
)
async def powerpoint_inspect_design(presentation_id: str = "active") -> DesignSnapshot:
    return await _call_powerpoint("inspect_design", presentation_id=presentation_id)


@mcp.tool(
    name="powerpoint_find",
    title="Find text in PowerPoint",
    description="Find text across slides, notes, masters, and custom layouts with guarded locators.",
    annotations=READ_ONLY,
)
async def powerpoint_find(
    query: str,
    presentation_id: str = "active",
    scopes: list[str] | None = None,
    match_case: bool = False,
    whole_word: bool = False,
    cursor: str | None = None,
    limit: int = 50,
) -> PowerPointFindResult:
    return await _call_powerpoint(
        "find",
        presentation_id=presentation_id,
        query=query,
        scopes=scopes,
        match_case=match_case,
        whole_word=whole_word,
        cursor=cursor,
        limit=limit,
    )


@mcp.tool(
    name="powerpoint_apply_edits",
    title="Apply a PowerPoint edit batch",
    description=(
        "Validate and apply up to 100 typed edits against the latest snapshot. Supports slides, "
        "masters/layouts, shapes, connectors, text, images, tables, charts, notes, transitions, "
        "and animations. Failed batches are rolled back internally when PowerPoint permits it."
    ),
    annotations=WRITE_DESTRUCTIVE,
)
async def powerpoint_apply_edits(
    snapshot_token: str,
    edits: list[PowerPointEditOperation],
    presentation_id: str = "active",
    dry_run: bool = False,
    confirm_destructive: bool = False,
) -> PowerPointApplyEditsResult:
    return await _call_powerpoint(
        "apply_edits",
        presentation_id=presentation_id,
        snapshot_token=snapshot_token,
        edits=edits,
        dry_run=dry_run,
        confirm_destructive=confirm_destructive,
    )


@mcp.tool(
    name="powerpoint_render_slides",
    title="Render PowerPoint slides",
    description="Render selected or all slides as PNG or JPG files in an existing local directory.",
    annotations=WRITE_DESTRUCTIVE,
)
async def powerpoint_render_slides(
    output_dir: str,
    presentation_id: str = "active",
    slide_ids: list[int] | None = None,
    image_format: str = "png",
    width_px: int = 1600,
    height_px: int | None = None,
    confirm_overwrite: bool = False,
) -> RenderSlidesResult:
    return await _call_powerpoint(
        "render_slides",
        presentation_id=presentation_id,
        output_dir=output_dir,
        slide_ids=slide_ids,
        image_format=image_format,
        width_px=width_px,
        height_px=height_px,
        confirm_overwrite=confirm_overwrite,
    )


@mcp.tool(
    name="powerpoint_save_presentation",
    title="Save a PowerPoint presentation",
    description="Save PPT/PPTX/PPTM/POT/PPS variants, optionally embedding TrueType fonts.",
    annotations=WRITE_DESTRUCTIVE,
)
async def powerpoint_save_presentation(
    presentation_id: str = "active",
    path: str | None = None,
    embed_fonts: bool = False,
    confirm_overwrite: bool = False,
) -> PresentationSaveResult:
    return await _call_powerpoint(
        "save_presentation",
        presentation_id=presentation_id,
        path=path,
        embed_fonts=embed_fonts,
        confirm_overwrite=confirm_overwrite,
    )


@mcp.tool(
    name="powerpoint_export_pdf",
    title="Export PowerPoint to PDF",
    description="Export slides, notes, outline, or handouts to an absolute local PDF path.",
    annotations=WRITE_DESTRUCTIVE,
)
async def powerpoint_export_pdf(
    output_path: str,
    presentation_id: str = "active",
    output_type: str = "slides",
    include_hidden: bool = False,
    start_slide: int | None = None,
    end_slide: int | None = None,
    confirm_overwrite: bool = False,
) -> PresentationExportResult:
    return await _call_powerpoint(
        "export_pdf",
        presentation_id=presentation_id,
        output_path=output_path,
        output_type=output_type,
        include_hidden=include_hidden,
        start_slide=start_slide,
        end_slide=end_slide,
        confirm_overwrite=confirm_overwrite,
    )


@mcp.tool(
    name="powerpoint_close_presentation",
    title="Close a PowerPoint presentation",
    description="Close with require_clean, save, or explicitly confirmed discard semantics.",
    annotations=WRITE_DESTRUCTIVE,
)
async def powerpoint_close_presentation(
    presentation_id: str = "active",
    disposition: str = "require_clean",
    confirm_destructive: bool = False,
) -> PresentationCloseResult:
    return await _call_powerpoint(
        "close_presentation",
        presentation_id=presentation_id,
        disposition=disposition,
        confirm_destructive=confirm_destructive,
    )


def run_stdio() -> None:
    mcp.run(transport="stdio")
