from __future__ import annotations

import pytest
from pydantic import TypeAdapter, ValidationError

from office_mcp.models import (
    EditOperation,
    InsertTocEdit,
    RangeLocator,
    TextFormat,
)
from office_mcp.powerpoint_models import PowerPointEditOperation


EDIT_ADAPTER = TypeAdapter(EditOperation)
POWERPOINT_EDIT_ADAPTER = TypeAdapter(PowerPointEditOperation)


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


def test_powerpoint_edit_union_supports_client_references_and_formatting() -> None:
    edit = POWERPOINT_EDIT_ADAPTER.validate_python(
        {
            "type": "add_shape",
            "canvas": {
                "kind": "slide",
                "slide": {"type": "client_slide", "client_id": "title_slide"},
            },
            "client_id": "hero",
            "shape_type": "rounded_rectangle",
            "geometry": {"left": 72, "top": 100, "width": 400, "height": 120},
            "text": "Quarterly results",
            "fill": {"color_hex": "#12abef", "transparency": 0.1},
        }
    )
    assert edit.type == "add_shape"
    assert edit.canvas.slide.client_id == "title_slide"
    assert edit.fill.color_hex == "#12ABEF"


def test_powerpoint_chart_data_dimensions_are_guarded() -> None:
    with pytest.raises(ValidationError, match="one value per category"):
        POWERPOINT_EDIT_ADAPTER.validate_python(
            {
                "type": "add_chart",
                "canvas": {"kind": "slide", "slide": {"type": "slide", "slide_id": 1}},
                "client_id": "chart",
                "geometry": {"left": 1, "top": 1, "width": 400, "height": 300},
                "chart_type": "column_clustered",
                "data": {
                    "categories": ["Q1", "Q2"],
                    "series": [{"name": "Sales", "values": [1]}],
                },
            }
        )


def test_powerpoint_contract_rejects_vba_operation() -> None:
    with pytest.raises(ValidationError):
        POWERPOINT_EDIT_ADAPTER.validate_python({"type": "run_vba", "code": "evil"})
