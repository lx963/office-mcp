from __future__ import annotations

import base64
import os
from pathlib import Path

import pytest

from office_mcp.errors import ConfirmationRequiredError, StaleSnapshotError
from office_mcp.models import (
    AddNoteEdit,
    DeleteRangeEdit,
    FormatParagraphEdit,
    FormatTableEdit,
    FormatTextEdit,
    InsertBreakEdit,
    InsertCaptionEdit,
    InsertFieldEdit,
    InsertHyperlinkEdit,
    InsertImageEdit,
    InsertTableEdit,
    InsertTextEdit,
    InsertTocEdit,
    ParagraphFormat,
    PositionSelector,
    ReplaceTextEdit,
    SetHeaderFooterEdit,
    SetPageLayoutEdit,
    SetTableCellEdit,
    TextFormat,
    UpdateFieldsEdit,
    UpdateTocEdit,
)
from office_mcp.word_backend import WordBackend
from office_mcp.word_service import WordService


pytestmark = pytest.mark.integration


def _apply(service: WordService, document_id: str, snapshot: str, edits, **kwargs) -> object:
    return service.call_sync(
        "apply_edits",
        document_id=document_id,
        snapshot_token=snapshot,
        edits=edits,
        dry_run=False,
        confirm_destructive=kwargs.get("confirm_destructive", False),
    )


@pytest.mark.skipif(
    os.environ.get("OFFICE_MCP_RUN_WPS_TESTS") != "1",
    reason="Set OFFICE_MCP_RUN_WPS_TESTS=1 to allow WPS Writer automation",
)
def test_wps_full_word_contract(tmp_path: Path) -> None:
    output_docx = tmp_path / "office-mcp-wps-integration.docx"
    output_pdf = tmp_path / "office-mcp-wps-integration.pdf"
    image_path = tmp_path / "pixel.png"
    image_path.write_bytes(
        base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUB"
            "AScY42YAAAAASUVORK5CYII="
        )
    )

    service = WordService(lambda: WordBackend(provider="wps"))
    document_id: str | None = None
    try:
        status = service.call_sync("status")
        assert status.word_provider == "wps"
        assert status.word_registered is True
        assert status.word_version is not None
        assert status.word_version.startswith("12.")

        created = service.call_sync("create_document", template_path=None)
        document_id = created.document_id
        seeded = _apply(
            service,
            document_id,
            created.snapshot_token,
            [
                InsertTextEdit(
                    type="insert_text",
                    target=PositionSelector(type="document_end"),
                    text=(
                        "WPS Compatibility Heading\r"
                        "Body text for formatting and notes.\r"
                        "Replace me.\r"
                        "Delete me.\r"
                    ),
                )
            ],
        )

        undo_batch = _apply(
            service,
            document_id,
            seeded.document.snapshot_token,
            [
                InsertTextEdit(
                    type="insert_text",
                    target=PositionSelector(type="document_end"),
                    text="Undo marker.\r",
                )
            ],
        )
        undone = service.call_sync(
            "undo_last_batch",
            document_id=document_id,
            batch_id=undo_batch.batch_id,
            snapshot_token=undo_batch.document.snapshot_token,
        )
        assert undone.undone_batch_id == undo_batch.batch_id
        assert not service.call_sync(
            "find", document_id=document_id, query="Undo marker."
        ).matches

        edits = [
            FormatTextEdit(
                type="format_text",
                target={"type": "find", "query": "Body text", "occurrence": 1},
                format=TextFormat(
                    font_size=13,
                    bold=True,
                    italic=True,
                    underline=True,
                    strike_through=False,
                    color_hex="#17365D",
                ),
            ),
            FormatParagraphEdit(
                type="format_paragraph",
                target={"type": "find", "query": "Body text", "occurrence": 1},
                format=ParagraphFormat(
                    alignment="justify",
                    line_spacing=1.25,
                    space_before=3,
                    space_after=6,
                    left_indent=12,
                    right_indent=6,
                    first_line_indent=18,
                    keep_with_next=False,
                    page_break_before=False,
                    list_mode="bullet",
                ),
            ),
            ReplaceTextEdit(
                type="replace_text",
                query="Replace me.",
                replacement="Replaced text.",
            ),
            DeleteRangeEdit(
                type="delete_range",
                target={"type": "find", "query": "Delete me.", "occurrence": 1},
            ),
        ]
        with pytest.raises(ConfirmationRequiredError):
            _apply(service, document_id, undone.document.snapshot_token, edits)
        preview = service.call_sync(
            "apply_edits",
            document_id=document_id,
            snapshot_token=undone.document.snapshot_token,
            edits=edits,
            dry_run=True,
            confirm_destructive=False,
        )
        assert preview.dry_run is True
        changed = _apply(
            service,
            document_id,
            undone.document.snapshot_token,
            edits,
            confirm_destructive=True,
        )
        with pytest.raises(StaleSnapshotError):
            _apply(
                service,
                document_id,
                undone.document.snapshot_token,
                [
                    InsertTextEdit(
                        type="insert_text",
                        target=PositionSelector(type="document_end"),
                        text="stale",
                    )
                ],
            )

        table_added = _apply(
            service,
            document_id,
            changed.document.snapshot_token,
            [
                InsertTableEdit(
                    type="insert_table",
                    target=PositionSelector(type="document_end"),
                    rows=2,
                    columns=2,
                    data=[["Name", "Value"], ["Status", "Initial"]],
                    autofit="window",
                    header_row=True,
                )
            ],
        )
        table_updated = _apply(
            service,
            document_id,
            table_added.document.snapshot_token,
            [
                SetTableCellEdit(
                    type="set_table_cell",
                    table_index=1,
                    row=2,
                    column=2,
                    text="Updated",
                ),
                FormatTableEdit(
                    type="format_table",
                    table_index=1,
                    autofit="content",
                    header_row=True,
                ),
            ],
        )
        image_added = _apply(
            service,
            document_id,
            table_updated.document.snapshot_token,
            [
                InsertImageEdit(
                    type="insert_image",
                    target=PositionSelector(type="document_end"),
                    path=str(image_path),
                    width_points=24,
                    height_points=24,
                    alt_text="WPS compatibility pixel",
                    caption=" WPS image",
                )
            ],
        )
        linked = _apply(
            service,
            document_id,
            image_added.document.snapshot_token,
            [
                InsertHyperlinkEdit(
                    type="insert_hyperlink",
                    target=PositionSelector(type="document_end"),
                    address="https://open.wps.cn/",
                    display_text="WPS Open Platform",
                    tooltip="WPS",
                )
            ],
        )
        laid_out = _apply(
            service,
            document_id,
            linked.document.snapshot_token,
            [
                SetHeaderFooterEdit(
                    type="set_header_footer",
                    section_index=1,
                    kind="header",
                    text="WPS Header",
                ),
                SetHeaderFooterEdit(
                    type="set_header_footer",
                    section_index=1,
                    kind="footer",
                    text="WPS Footer",
                ),
                SetPageLayoutEdit(
                    type="set_page_layout",
                    section_index=1,
                    orientation="portrait",
                    top_margin=72,
                    bottom_margin=72,
                    left_margin=72,
                    right_margin=72,
                    header_distance=36,
                    footer_distance=36,
                ),
            ],
        )
        annotated = _apply(
            service,
            document_id,
            laid_out.document.snapshot_token,
            [
                AddNoteEdit(
                    type="add_note",
                    target={"type": "find", "query": "notes", "occurrence": 1},
                    note_kind="footnote",
                    text="WPS footnote",
                ),
                AddNoteEdit(
                    type="add_note",
                    target={"type": "find", "query": "formatting", "occurrence": 1},
                    note_kind="endnote",
                    text="WPS endnote",
                ),
                InsertFieldEdit(
                    type="insert_field",
                    target=PositionSelector(type="document_end"),
                    field_type="page",
                ),
                InsertCaptionEdit(
                    type="insert_caption",
                    target={
                        "type": "find",
                        "query": "WPS Compatibility Heading",
                        "occurrence": 1,
                    },
                    label="figure",
                    title=" WPS explicit caption",
                    position="below",
                ),
            ],
        )
        broken = _apply(
            service,
            document_id,
            annotated.document.snapshot_token,
            [
                InsertBreakEdit(
                    type="insert_break",
                    target=PositionSelector(type="document_end"),
                    break_type="page",
                )
            ],
        )
        toc_added = _apply(
            service,
            document_id,
            broken.document.snapshot_token,
            [
                InsertTocEdit(
                    type="insert_toc",
                    target=PositionSelector(type="document_start"),
                    upper_heading_level=1,
                    lower_heading_level=3,
                    hyperlinks=True,
                )
            ],
        )
        finalized = _apply(
            service,
            document_id,
            toc_added.document.snapshot_token,
            [
                UpdateTocEdit(type="update_toc"),
                UpdateFieldsEdit(type="update_fields", scope="all_stories"),
            ],
        )

        listed = service.call_sync("list_documents")
        assert any(item.document_id == document_id for item in listed.documents)
        first_page = service.call_sync(
            "read_document", document_id=document_id, limit=2, include=None
        )
        assert first_page.next_cursor is not None
        second_page = service.call_sync(
            "read_document",
            document_id=document_id,
            cursor=first_page.next_cursor,
            limit=200,
            include=None,
        )
        blocks = first_page.blocks + second_page.blocks
        kinds = {block.kind for block in blocks}
        assert {
            "table",
            "image",
            "header",
            "footer",
            "footnote",
            "endnote",
            "field",
            "toc",
        } <= kinds
        assert service.call_sync(
            "find", document_id=document_id, query="Replaced text."
        ).matches

        saved = service.call_sync(
            "save_document",
            document_id=document_id,
            path=str(output_docx),
            confirm_overwrite=False,
        )
        assert Path(saved.path).is_file()
        exported = service.call_sync(
            "export_pdf",
            document_id=document_id,
            output_path=str(output_pdf),
            confirm_overwrite=False,
        )
        assert Path(exported.output_path).is_file()
        assert output_pdf.stat().st_size > 0
        service.call_sync(
            "save_document",
            document_id=document_id,
            path=None,
            confirm_overwrite=True,
        )
        closed = service.call_sync(
            "close_document",
            document_id=document_id,
            disposition="require_clean",
            confirm_destructive=False,
        )
        assert closed.closed
        document_id = None

        reopened = service.call_sync(
            "open_document", path=str(output_docx), read_only=False
        )
        document_id = reopened.document_id
        reopened_snapshot = service.call_sync(
            "read_document", document_id=document_id, limit=200, include=None
        )
        assert any(block.kind == "table" for block in reopened_snapshot.blocks)
        service.call_sync(
            "close_document",
            document_id=document_id,
            disposition="require_clean",
            confirm_destructive=False,
        )
        document_id = None
    finally:
        if document_id is not None:
            try:
                service.call_sync(
                    "close_document",
                    document_id=document_id,
                    disposition="discard",
                    confirm_destructive=True,
                )
            except Exception:
                pass
        service.close()
