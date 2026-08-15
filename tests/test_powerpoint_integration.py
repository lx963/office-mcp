from __future__ import annotations

import os
from pathlib import Path

import pytest

from office_mcp.powerpoint_models import (
    AddChartEdit,
    AddSlideEdit,
    AddTableEdit,
    AddTextboxEdit,
    ChartData,
    ChartSeries,
    ClientSlideSelector,
    Geometry,
    SlideCanvasSelector,
)
from office_mcp.powerpoint_service import PowerPointService


pytestmark = pytest.mark.integration


@pytest.mark.skipif(
    os.environ.get("OFFICE_MCP_RUN_POWERPOINT_TESTS") != "1",
    reason="Set OFFICE_MCP_RUN_POWERPOINT_TESTS=1 to allow PowerPoint automation",
)
def test_real_powerpoint_create_edit_save_render_export_and_close(tmp_path: Path) -> None:
    output_pptx = tmp_path / "office-mcp-integration.pptx"
    output_pdf = tmp_path / "office-mcp-integration.pdf"
    service = PowerPointService()
    presentation_id = None
    try:
        created = service.call_sync("create_presentation", template_path=None)
        presentation_id = created.presentation_id
        slide = ClientSlideSelector(type="client_slide", client_id="slide")
        canvas = SlideCanvasSelector(kind="slide", slide=slide)
        result = service.call_sync(
            "apply_edits",
            presentation_id=presentation_id,
            snapshot_token=created.snapshot_token,
            edits=[
                AddSlideEdit(type="add_slide", client_id="slide", name="Overview"),
                AddTextboxEdit(
                    type="add_textbox",
                    canvas=canvas,
                    client_id="title",
                    geometry=Geometry(left=60, top=30, width=840, height=80),
                    text="Office MCP PowerPoint integration",
                ),
                AddTableEdit(
                    type="add_table",
                    canvas=canvas,
                    client_id="table",
                    geometry=Geometry(left=60, top=140, width=360, height=220),
                    rows=2,
                    columns=2,
                    data=[["Name", "Value"], ["Status", "OK"]],
                ),
                AddChartEdit(
                    type="add_chart",
                    canvas=canvas,
                    client_id="chart",
                    geometry=Geometry(left=450, top=140, width=450, height=300),
                    chart_type="column_clustered",
                    data=ChartData(
                        categories=["Q1", "Q2"],
                        series=[ChartSeries(name="Sales", values=[10, 14])],
                    ),
                    title="Sales",
                ),
            ],
            dry_run=False,
            confirm_destructive=False,
        )
        assert len(result.created) == 4
        snapshot = service.call_sync(
            "read_presentation",
            presentation_id=presentation_id,
            cursor=None,
            limit=20,
            include=["slides", "shapes", "text", "tables", "charts", "notes", "animations"],
        )
        assert len(snapshot.slides) == 1
        assert any(shape.table is not None for shape in snapshot.slides[0].shapes)
        assert any(shape.chart is not None for shape in snapshot.slides[0].shapes)
        found = service.call_sync(
            "find",
            presentation_id=presentation_id,
            query="PowerPoint integration",
            scopes=["slides"],
            match_case=False,
            whole_word=False,
            cursor=None,
            limit=20,
        )
        assert len(found.matches) == 1
        design = service.call_sync("inspect_design", presentation_id=presentation_id)
        assert design.designs and design.designs[0].layouts
        saved = service.call_sync(
            "save_presentation",
            presentation_id=presentation_id,
            path=str(output_pptx),
            embed_fonts=False,
            confirm_overwrite=False,
        )
        assert Path(saved.path).is_file()
        rendered = service.call_sync(
            "render_slides",
            presentation_id=presentation_id,
            output_dir=str(tmp_path),
            slide_ids=None,
            image_format="png",
            width_px=960,
            height_px=None,
            confirm_overwrite=False,
        )
        assert rendered.slides and all(Path(item.output_path).is_file() for item in rendered.slides)
        exported = service.call_sync(
            "export_pdf",
            presentation_id=presentation_id,
            output_path=str(output_pdf),
            output_type="slides",
            include_hidden=False,
            start_slide=None,
            end_slide=None,
            confirm_overwrite=False,
        )
        assert Path(exported.output_path).is_file()
        service.call_sync(
            "save_presentation",
            presentation_id=presentation_id,
            path=None,
            embed_fonts=False,
            confirm_overwrite=True,
        )
        service.call_sync(
            "close_presentation",
            presentation_id=presentation_id,
            disposition="require_clean",
            confirm_destructive=False,
        )
        presentation_id = None
    finally:
        if presentation_id is not None:
            try:
                service.call_sync(
                    "close_presentation",
                    presentation_id=presentation_id,
                    disposition="discard",
                    confirm_destructive=True,
                )
            except Exception:
                pass
        service.close()
