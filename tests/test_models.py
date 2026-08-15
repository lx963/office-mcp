from __future__ import annotations

import pytest
from pydantic import TypeAdapter, ValidationError

from office_mcp.models import (
    EditOperation,
    InsertTocEdit,
    RangeLocator,
    TextFormat,
)


EDIT_ADAPTER = TypeAdapter(EditOperation)


def test_edit_union_selects_operation_and_target() -> None:
    edit = EDIT_ADAPTER.validate_python(
        {
            "type": "format_text",
            "target": {"type": "find", "query": "Quarterly result", "occurrence": 2},
            "format": {"bold": True, "color_hex": "#12abEF"},
        }
    )

    assert edit.type == "format_text"
    assert edit.target.type == "find"
    assert edit.format.color_hex == "#12ABEF"


def test_edit_union_rejects_unknown_operations() -> None:
    with pytest.raises(ValidationError):
        EDIT_ADAPTER.validate_python({"type": "run_vba", "code": "evil"})


def test_contract_models_forbid_unexpected_fields() -> None:
    with pytest.raises(ValidationError):
        TextFormat(bold=True, macro="nope")


def test_locator_rejects_reverse_range() -> None:
    with pytest.raises(ValidationError):
        RangeLocator(
            document_id="doc_1",
            start=10,
            end=2,
            text_sha256="0" * 64,
        )


def test_toc_heading_level_order() -> None:
    with pytest.raises(ValidationError):
        InsertTocEdit(
            type="insert_toc",
            target={"type": "document_start"},
            upper_heading_level=4,
            lower_heading_level=2,
        )

