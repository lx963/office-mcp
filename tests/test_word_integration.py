from __future__ import annotations

import os
from pathlib import Path

import pytest

from office_mcp.models import (
    AddNoteEdit,
    InsertFieldEdit,
    InsertTableEdit,
    InsertTextEdit,
    PositionSelector,
    SetHeaderFooterEdit,
    SetPageLayoutEdit,
)
from office_mcp.word_service import WordService


pytestmark = pytest.mark.integration


@pytest.mark.skipif(
    os.environ.get("OFFICE_MCP_RUN_WORD_TESTS") != "1",
    reason="Set OFFICE_MCP_RUN_WORD_TESTS=1 to allow Microsoft Word automation",
)
def test_real_word_create_edit_save_export_and_close(tmp_path: Path) -> None:
    output_docx = tmp_path / "office-mcp-integration.docx"
    output_pdf = tmp_path / "office-mcp-integration.pdf"
    service = WordService()
    document_id = None
    try:
        created = service.call_sync("create_document", template_path=None)
        document_id = created.document_id

        first = service.call_sync(
            "apply_edits",
            document_id=document_id,
            snapshot_token=created.snapshot_token,
            edits=[
                InsertTextEdit(
                    type="insert_text",
                    target=PositionSelector(type="document_end"),
                    text="Office MCP integration\rBody paragraph for footnote.\r",
                )
            ],
            dry_run=False,
            confirm_destructive=False,
        )
        second = service.call_sync(
            "apply_edits",
            document_id=document_id,
            snapshot_token=first.document.snapshot_token,
            edits=[
                InsertTableEdit(
                    type="insert_table",
                    target=PositionSelector(type="document_end"),
                    rows=2,
                    columns=2,
                    data=[["Name", "Value"], ["Status", "OK"]],
                    header_row=True,
                ),
                SetHeaderFooterEdit(
                    type="set_header_footer",
                    section_index=1,
                    kind="header",
                    text="Office MCP",
                ),
                SetPageLayoutEdit(
                    type="set_page_layout",
                    section_index=1,
                    orientation="portrait",
                    top_margin=72,
                    bottom_margin=72,
                    left_margin=72,
                    right_margin=72,
                ),
                AddNoteEdit(
                    type="add_note",
                    target={"type": "find", "query": "footnote", "occurrence": 1},
                    text="Created through Office MCP.",
                ),
                InsertFieldEdit(
                    type="insert_field",
                    target=PositionSelector(type="document_end"),
                    field_type="page",
                ),
            ],
            dry_run=False,
            confirm_destructive=False,
        )
        snapshot = service.call_sync(
            "read_document",
            document_id=document_id,
            limit=200,
            include=None,
        )
        assert any(block.kind == "table" for block in snapshot.blocks)
        assert any(block.kind == "footnote" for block in snapshot.blocks)
        assert any(block.kind == "field" for block in snapshot.blocks)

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

        # Word may repaginate/update fields during PDF export and mark the
        # document dirty again. Persist that state explicitly before requiring
        # a clean close.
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
