"""Pydantic schemas for the public PowerPoint MCP contract."""

from __future__ import annotations

from typing import Annotated, Literal

from pydantic import Field, field_validator, model_validator

from .models import ContractModel


class PowerPointCapabilities(ContractModel):
    embedded_chart_data: bool = False
    svg_images: bool = False
    pdf_export: bool = True
    slide_rendering: bool = True


class PowerPointStatus(ContractModel):
    supported_platform: bool
    powerpoint_registered: bool
    powerpoint_running: bool
    powerpoint_version: str | None = None
    office_product: str | None = None
    office_platform: str | None = None
    excel_registered: bool = False
    active_presentation_id: str | None = None
    active_presentation_name: str | None = None
    capabilities: PowerPointCapabilities = Field(default_factory=PowerPointCapabilities)
    message: str


class PresentationRef(ContractModel):
    presentation_id: str
    name: str
    path: str | None = None
    active: bool = False
    read_only: bool = False
    saved: bool = False
    owned_by_server: bool = False
    slide_count: int = 0
    slide_width_points: float
    slide_height_points: float
    snapshot_token: str


class PresentationList(ContractModel):
    presentations: list[PresentationRef]


class SlideLocator(ContractModel):
    presentation_id: str
    slide_id: int = Field(gt=0)
    index: int = Field(ge=1)
    fingerprint: str


class ShapeLocator(ContractModel):
    presentation_id: str
    canvas_kind: Literal["slide", "master", "layout"]
    canvas_id: str
    shape_id: int = Field(gt=0)
    name: str
    fingerprint: str


class ColorFill(ContractModel):
    color_hex: str | None = None
    transparency: float | None = Field(default=None, ge=0, le=1)
    visible: bool | None = None

    @field_validator("color_hex")
    @classmethod
    def validate_color(cls, value: str | None) -> str | None:
        return _normalize_color(value)


class LineFormat(ContractModel):
    color_hex: str | None = None
    transparency: float | None = Field(default=None, ge=0, le=1)
    width_points: float | None = Field(default=None, ge=0, le=100)
    dash: Literal["solid", "dash", "dot", "dash_dot"] | None = None
    begin_arrow: Literal["none", "triangle", "stealth", "diamond", "oval"] | None = None
    end_arrow: Literal["none", "triangle", "stealth", "diamond", "oval"] | None = None
    visible: bool | None = None

    @field_validator("color_hex")
    @classmethod
    def validate_color(cls, value: str | None) -> str | None:
        return _normalize_color(value)


class PowerPointTextFormat(ContractModel):
    font_name: str | None = None
    font_size: float | None = Field(default=None, gt=0, le=300)
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    color_hex: str | None = None
    language_id: int | None = Field(default=None, ge=0, le=65535)

    @field_validator("color_hex")
    @classmethod
    def validate_color(cls, value: str | None) -> str | None:
        return _normalize_color(value)


class PowerPointParagraphFormat(ContractModel):
    alignment: Literal["left", "center", "right", "justify"] | None = None
    bullet: bool | None = None
    bullet_character: str | None = Field(default=None, max_length=1)
    indent_level: int | None = Field(default=None, ge=1, le=9)
    space_before: float | None = Field(default=None, ge=0, le=500)
    space_after: float | None = Field(default=None, ge=0, le=500)
    line_spacing: float | None = Field(default=None, gt=0, le=500)


class TextFrameFormat(ContractModel):
    margin_left: float | None = Field(default=None, ge=0, le=500)
    margin_right: float | None = Field(default=None, ge=0, le=500)
    margin_top: float | None = Field(default=None, ge=0, le=500)
    margin_bottom: float | None = Field(default=None, ge=0, le=500)
    word_wrap: bool | None = None
    auto_size: Literal["none", "shrink_text", "shape_to_fit_text"] | None = None
    vertical_anchor: Literal["top", "middle", "bottom"] | None = None


class ChartSeries(ContractModel):
    name: str
    values: list[float] = Field(min_length=1, max_length=500)


class ChartData(ContractModel):
    categories: list[str] = Field(min_length=1, max_length=500)
    series: list[ChartSeries] = Field(min_length=1, max_length=50)

    @model_validator(mode="after")
    def validate_dimensions(self) -> "ChartData":
        expected = len(self.categories)
        if any(len(item.values) != expected for item in self.series):
            raise ValueError("each chart series must have one value per category")
        return self


class ChartSeriesSnapshot(ContractModel):
    name: str
    values: list[float | str | None] = Field(default_factory=list)


class ChartSnapshot(ContractModel):
    chart_type: str | None = None
    title: str | None = None
    categories: list[str] = Field(default_factory=list)
    series: list[ChartSeriesSnapshot] = Field(default_factory=list)


class TableSnapshot(ContractModel):
    rows: int
    columns: int
    cells: list[list[str]] = Field(default_factory=list)


class AnimationSnapshot(ContractModel):
    index: int
    shape_id: int | None = None
    effect: str
    trigger: str
    duration: float | None = None
    delay: float | None = None


class ShapeSnapshot(ContractModel):
    locator: ShapeLocator
    shape_type: str
    left: float
    top: float
    width: float
    height: float
    rotation: float = 0
    z_order: int | None = None
    text: str | None = None
    alt_text: str | None = None
    fill: ColorFill | None = None
    line: LineFormat | None = None
    table: TableSnapshot | None = None
    chart: ChartSnapshot | None = None
    children: list["ShapeSnapshot"] = Field(default_factory=list)


class SlideSnapshot(ContractModel):
    locator: SlideLocator
    name: str
    hidden: bool = False
    design_id: str | None = None
    layout_id: str | None = None
    layout_name: str | None = None
    section_name: str | None = None
    notes: str | None = None
    transition: str | None = None
    shapes: list[ShapeSnapshot] = Field(default_factory=list)
    animations: list[AnimationSnapshot] = Field(default_factory=list)


class PresentationSnapshot(ContractModel):
    presentation: PresentationRef
    title: str | None = None
    author: str | None = None
    subject: str | None = None
    template_name: str | None = None
    slides: list[SlideSnapshot]
    next_cursor: str | None = None


class LayoutSnapshot(ContractModel):
    layout_id: str
    design_id: str
    index: int
    name: str
    preserved: bool = False
    shapes: list[ShapeSnapshot] = Field(default_factory=list)


class DesignSummary(ContractModel):
    design_id: str
    index: int
    name: str
    template_name: str | None = None
    master_shapes: list[ShapeSnapshot] = Field(default_factory=list)
    layouts: list[LayoutSnapshot] = Field(default_factory=list)


class DesignSnapshot(ContractModel):
    presentation: PresentationRef
    designs: list[DesignSummary]


class TextSpan(ContractModel):
    start: int = Field(ge=0)
    length: int = Field(ge=1)


class PowerPointFindMatch(ContractModel):
    shape: ShapeLocator | None = None
    slide: SlideLocator | None = None
    scope: Literal["slide", "notes", "master", "layout"]
    span: TextSpan
    text_preview: str
    ordinal: int


class PowerPointFindResult(ContractModel):
    presentation: PresentationRef
    matches: list[PowerPointFindMatch]
    next_cursor: str | None = None


class ExistingSlideSelector(ContractModel):
    type: Literal["slide"]
    slide_id: int = Field(gt=0)


class ClientSlideSelector(ContractModel):
    type: Literal["client_slide"]
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")


SlideSelector = Annotated[
    ExistingSlideSelector | ClientSlideSelector,
    Field(discriminator="type"),
]


class SlideCanvasSelector(ContractModel):
    kind: Literal["slide"]
    slide: SlideSelector


class MasterCanvasSelector(ContractModel):
    kind: Literal["master"]
    design_id: str


class LayoutCanvasSelector(ContractModel):
    kind: Literal["layout"]
    layout_id: str


CanvasSelector = Annotated[
    SlideCanvasSelector | MasterCanvasSelector | LayoutCanvasSelector,
    Field(discriminator="kind"),
]


class ExistingShapeSelector(ContractModel):
    type: Literal["shape"]
    locator: ShapeLocator


class ClientShapeSelector(ContractModel):
    type: Literal["client_shape"]
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")


ShapeSelector = Annotated[
    ExistingShapeSelector | ClientShapeSelector,
    Field(discriminator="type"),
]


class Geometry(ContractModel):
    left: float = Field(ge=-100000, le=100000)
    top: float = Field(ge=-100000, le=100000)
    width: float = Field(gt=0, le=100000)
    height: float = Field(gt=0, le=100000)


class SetPageSetupEdit(ContractModel):
    type: Literal["set_page_setup"]
    width_points: float = Field(gt=0, le=10000)
    height_points: float = Field(gt=0, le=10000)
    first_slide_number: int | None = Field(default=None, ge=0, le=9999)


class SetPresentationPropertiesEdit(ContractModel):
    type: Literal["set_presentation_properties"]
    title: str | None = None
    author: str | None = None
    subject: str | None = None
    keywords: str | None = None
    comments: str | None = None


class ApplyTemplateEdit(ContractModel):
    type: Literal["apply_template"]
    path: str
    slide_ids: list[int] | None = None


class AddSlideEdit(ContractModel):
    type: Literal["add_slide"]
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    index: int | None = Field(default=None, ge=1)
    layout_id: str | None = None
    name: str | None = None


class DuplicateSlideEdit(ContractModel):
    type: Literal["duplicate_slide"]
    slide: SlideSelector
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    index: int | None = Field(default=None, ge=1)


class DeleteSlideEdit(ContractModel):
    type: Literal["delete_slide"]
    slide: SlideSelector


class MoveSlideEdit(ContractModel):
    type: Literal["move_slide"]
    slide: SlideSelector
    index: int = Field(ge=1)


class SetSlideHiddenEdit(ContractModel):
    type: Literal["set_slide_hidden"]
    slide: SlideSelector
    hidden: bool


class SetSlideBackgroundEdit(ContractModel):
    type: Literal["set_slide_background"]
    slide: SlideSelector
    fill: ColorFill


class SetSlideLayoutEdit(ContractModel):
    type: Literal["set_slide_layout"]
    slide: SlideSelector
    layout_id: str


class SetSlideTransitionEdit(ContractModel):
    type: Literal["set_slide_transition"]
    slide: SlideSelector
    effect: Literal[
        "none", "cut", "fade", "fade_smoothly", "push_left", "push_right", "push_up", "push_down"
    ] = "none"
    duration: float | None = Field(default=None, ge=0, le=60)
    advance_on_click: bool = True
    advance_after_seconds: float | None = Field(default=None, ge=0, le=3600)


class SetSpeakerNotesEdit(ContractModel):
    type: Literal["set_speaker_notes"]
    slide: SlideSelector
    text: str


class AddSectionEdit(ContractModel):
    type: Literal["add_section"]
    name: str = Field(min_length=1, max_length=255)
    before_slide: SlideSelector | None = None


class RenameSectionEdit(ContractModel):
    type: Literal["rename_section"]
    section_index: int = Field(ge=1)
    name: str = Field(min_length=1, max_length=255)


class DeleteSectionEdit(ContractModel):
    type: Literal["delete_section"]
    section_index: int = Field(ge=1)
    delete_slides: bool = False


class AddLayoutEdit(ContractModel):
    type: Literal["add_layout"]
    design_id: str
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    name: str = Field(min_length=1, max_length=255)
    index: int | None = Field(default=None, ge=1)


class DuplicateLayoutEdit(ContractModel):
    type: Literal["duplicate_layout"]
    layout_id: str
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    name: str | None = None


class RenameLayoutEdit(ContractModel):
    type: Literal["rename_layout"]
    layout_id: str
    name: str = Field(min_length=1, max_length=255)


class DeleteLayoutEdit(ContractModel):
    type: Literal["delete_layout"]
    layout_id: str


class AddTextboxEdit(ContractModel):
    type: Literal["add_textbox"]
    canvas: CanvasSelector
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    geometry: Geometry
    text: str = ""
    text_format: PowerPointTextFormat | None = None
    paragraph_format: PowerPointParagraphFormat | None = None
    text_frame: TextFrameFormat | None = None
    name: str | None = None
    alt_text: str | None = None


class AddShapeEdit(ContractModel):
    type: Literal["add_shape"]
    canvas: CanvasSelector
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    shape_type: Literal[
        "rectangle", "rounded_rectangle", "oval", "triangle", "diamond", "hexagon",
        "chevron", "right_arrow", "left_arrow", "up_arrow", "down_arrow", "star5", "callout"
    ]
    geometry: Geometry
    text: str | None = None
    fill: ColorFill | None = None
    line: LineFormat | None = None
    text_format: PowerPointTextFormat | None = None
    name: str | None = None
    alt_text: str | None = None


class AddConnectorEdit(ContractModel):
    type: Literal["add_connector"]
    canvas: CanvasSelector
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    connector_type: Literal["straight", "elbow", "curve"] = "straight"
    begin_x: float
    begin_y: float
    end_x: float
    end_y: float
    begin_shape: ShapeSelector | None = None
    begin_site: int = Field(default=1, ge=1)
    end_shape: ShapeSelector | None = None
    end_site: int = Field(default=1, ge=1)
    line: LineFormat | None = None
    name: str | None = None


class AddImageEdit(ContractModel):
    type: Literal["add_image"]
    canvas: CanvasSelector
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    path: str
    geometry: Geometry
    fit: Literal["stretch", "contain", "cover"] = "contain"
    name: str | None = None
    alt_text: str | None = None


class AddTableEdit(ContractModel):
    type: Literal["add_table"]
    canvas: CanvasSelector
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    geometry: Geometry
    rows: int = Field(ge=1, le=100)
    columns: int = Field(ge=1, le=50)
    data: list[list[str]] | None = None
    name: str | None = None

    @model_validator(mode="after")
    def validate_data(self) -> "AddTableEdit":
        if self.data is not None:
            if len(self.data) > self.rows or any(len(row) > self.columns for row in self.data):
                raise ValueError("table data exceeds declared rows or columns")
        return self


class AddChartEdit(ContractModel):
    type: Literal["add_chart"]
    canvas: CanvasSelector
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    geometry: Geometry
    chart_type: Literal[
        "column_clustered", "column_stacked", "bar_clustered", "bar_stacked", "line",
        "line_markers", "area", "pie", "doughnut", "scatter", "radar", "combo_column_line"
    ]
    data: ChartData
    title: str | None = None
    legend_position: Literal["none", "top", "bottom", "left", "right"] = "right"
    show_data_labels: bool = False
    name: str | None = None
    alt_text: str | None = None


class DeleteShapeEdit(ContractModel):
    type: Literal["delete_shape"]
    shape: ShapeSelector


class DuplicateShapeEdit(ContractModel):
    type: Literal["duplicate_shape"]
    shape: ShapeSelector
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    offset_x: float = 12
    offset_y: float = 12


class MoveResizeShapeEdit(ContractModel):
    type: Literal["move_resize_shape"]
    shape: ShapeSelector
    left: float | None = None
    top: float | None = None
    width: float | None = Field(default=None, gt=0, le=100000)
    height: float | None = Field(default=None, gt=0, le=100000)
    rotation: float | None = Field(default=None, ge=-36000, le=36000)

    @model_validator(mode="after")
    def require_change(self) -> "MoveResizeShapeEdit":
        if all(getattr(self, key) is None for key in ("left", "top", "width", "height", "rotation")):
            raise ValueError("move_resize_shape requires at least one changed property")
        return self


class SetShapeNameEdit(ContractModel):
    type: Literal["set_shape_name"]
    shape: ShapeSelector
    name: str = Field(min_length=1, max_length=255)


class SetAltTextEdit(ContractModel):
    type: Literal["set_alt_text"]
    shape: ShapeSelector
    text: str


class SetShapeFillEdit(ContractModel):
    type: Literal["set_shape_fill"]
    shape: ShapeSelector
    fill: ColorFill


class SetShapeLineEdit(ContractModel):
    type: Literal["set_shape_line"]
    shape: ShapeSelector
    line: LineFormat


class SetShapeTextEdit(ContractModel):
    type: Literal["set_shape_text"]
    shape: ShapeSelector
    text: str


class FormatShapeTextEdit(ContractModel):
    type: Literal["format_shape_text"]
    shape: ShapeSelector
    span: TextSpan | None = None
    format: PowerPointTextFormat


class FormatShapeParagraphEdit(ContractModel):
    type: Literal["format_shape_paragraph"]
    shape: ShapeSelector
    paragraph_index: int | None = Field(default=None, ge=1)
    format: PowerPointParagraphFormat


class SetTextFrameEdit(ContractModel):
    type: Literal["set_text_frame"]
    shape: ShapeSelector
    format: TextFrameFormat


class SetZOrderEdit(ContractModel):
    type: Literal["set_z_order"]
    shape: ShapeSelector
    command: Literal["bring_to_front", "bring_forward", "send_backward", "send_to_back"]


class GroupShapesEdit(ContractModel):
    type: Literal["group_shapes"]
    shapes: list[ShapeSelector] = Field(min_length=2, max_length=100)
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    name: str | None = None


class UngroupShapeEdit(ContractModel):
    type: Literal["ungroup_shape"]
    shape: ShapeSelector


class SetTableCellEdit(ContractModel):
    type: Literal["set_table_cell"]
    shape: ShapeSelector
    row: int = Field(ge=1)
    column: int = Field(ge=1)
    text: str
    fill: ColorFill | None = None
    text_format: PowerPointTextFormat | None = None


class MergeTableCellsEdit(ContractModel):
    type: Literal["merge_table_cells"]
    shape: ShapeSelector
    start_row: int = Field(ge=1)
    start_column: int = Field(ge=1)
    end_row: int = Field(ge=1)
    end_column: int = Field(ge=1)


class SplitTableCellEdit(ContractModel):
    type: Literal["split_table_cell"]
    shape: ShapeSelector
    row: int = Field(ge=1)
    column: int = Field(ge=1)
    rows: int = Field(ge=1, le=20)
    columns: int = Field(ge=1, le=20)


class FormatTableEdit(ContractModel):
    type: Literal["format_table"]
    shape: ShapeSelector
    fill: ColorFill | None = None
    text_format: PowerPointTextFormat | None = None
    first_row_header: bool | None = None
    banded_rows: bool | None = None


class SetChartDataEdit(ContractModel):
    type: Literal["set_chart_data"]
    shape: ShapeSelector
    data: ChartData


class FormatChartEdit(ContractModel):
    type: Literal["format_chart"]
    shape: ShapeSelector
    chart_type: Literal[
        "column_clustered", "column_stacked", "bar_clustered", "bar_stacked", "line",
        "line_markers", "area", "pie", "doughnut", "scatter", "radar", "combo_column_line"
    ] | None = None
    title: str | None = None
    legend_position: Literal["none", "top", "bottom", "left", "right"] | None = None
    show_data_labels: bool | None = None
    category_axis_title: str | None = None
    value_axis_title: str | None = None


class SetHyperlinkEdit(ContractModel):
    type: Literal["set_hyperlink"]
    shape: ShapeSelector
    address: str
    tooltip: str | None = None


class AddAnimationEdit(ContractModel):
    type: Literal["add_animation"]
    slide: SlideSelector
    shape: ShapeSelector
    client_id: str = Field(pattern=r"^[A-Za-z_][A-Za-z0-9_.:-]{0,63}$")
    effect: Literal[
        "appear", "fade", "fly", "wipe", "zoom", "float", "split", "wheel", "grow_shrink", "spin"
    ]
    trigger: Literal["on_click", "with_previous", "after_previous"] = "on_click"
    duration: float = Field(default=0.5, gt=0, le=60)
    delay: float = Field(default=0, ge=0, le=3600)


class UpdateAnimationEdit(ContractModel):
    type: Literal["update_animation"]
    slide: SlideSelector
    animation_index: int = Field(ge=1)
    trigger: Literal["on_click", "with_previous", "after_previous"] | None = None
    duration: float | None = Field(default=None, gt=0, le=60)
    delay: float | None = Field(default=None, ge=0, le=3600)


class DeleteAnimationEdit(ContractModel):
    type: Literal["delete_animation"]
    slide: SlideSelector
    animation_index: int = Field(ge=1)


class ReorderAnimationEdit(ContractModel):
    type: Literal["reorder_animation"]
    slide: SlideSelector
    animation_index: int = Field(ge=1)
    new_index: int = Field(ge=1)


PowerPointEditOperation = Annotated[
    SetPageSetupEdit
    | SetPresentationPropertiesEdit
    | ApplyTemplateEdit
    | AddSlideEdit
    | DuplicateSlideEdit
    | DeleteSlideEdit
    | MoveSlideEdit
    | SetSlideHiddenEdit
    | SetSlideBackgroundEdit
    | SetSlideLayoutEdit
    | SetSlideTransitionEdit
    | SetSpeakerNotesEdit
    | AddSectionEdit
    | RenameSectionEdit
    | DeleteSectionEdit
    | AddLayoutEdit
    | DuplicateLayoutEdit
    | RenameLayoutEdit
    | DeleteLayoutEdit
    | AddTextboxEdit
    | AddShapeEdit
    | AddConnectorEdit
    | AddImageEdit
    | AddTableEdit
    | AddChartEdit
    | DeleteShapeEdit
    | DuplicateShapeEdit
    | MoveResizeShapeEdit
    | SetShapeNameEdit
    | SetAltTextEdit
    | SetShapeFillEdit
    | SetShapeLineEdit
    | SetShapeTextEdit
    | FormatShapeTextEdit
    | FormatShapeParagraphEdit
    | SetTextFrameEdit
    | SetZOrderEdit
    | GroupShapesEdit
    | UngroupShapeEdit
    | SetTableCellEdit
    | MergeTableCellsEdit
    | SplitTableCellEdit
    | FormatTableEdit
    | SetChartDataEdit
    | FormatChartEdit
    | SetHyperlinkEdit
    | AddAnimationEdit
    | UpdateAnimationEdit
    | DeleteAnimationEdit
    | ReorderAnimationEdit,
    Field(discriminator="type"),
]


class PowerPointChangeSummary(ContractModel):
    operation_index: int
    operation_type: str
    description: str
    affected_count: int = 1


class CreatedObjectRef(ContractModel):
    client_id: str
    kind: Literal["slide", "shape", "layout", "animation"]
    slide: SlideLocator | None = None
    shape: ShapeLocator | None = None
    layout_id: str | None = None
    animation_index: int | None = None


class PowerPointApplyEditsResult(ContractModel):
    presentation: PresentationRef
    dry_run: bool
    batch_id: str | None = None
    changes: list[PowerPointChangeSummary]
    created: list[CreatedObjectRef] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class PresentationSaveResult(ContractModel):
    presentation: PresentationRef
    path: str
    format: str


class PresentationExportResult(ContractModel):
    presentation: PresentationRef
    output_path: str


class RenderedSlide(ContractModel):
    slide_id: int
    slide_index: int
    output_path: str


class RenderSlidesResult(ContractModel):
    presentation: PresentationRef
    format: Literal["png", "jpg"]
    slides: list[RenderedSlide]


class PresentationCloseResult(ContractModel):
    presentation_id: str
    closed: bool
    application_quit: bool = False


def _normalize_color(value: str | None) -> str | None:
    if value is None:
        return None
    normalized = value.removeprefix("#").upper()
    if len(normalized) != 6 or any(ch not in "0123456789ABCDEF" for ch in normalized):
        raise ValueError("color_hex must be a six-digit RGB value")
    return f"#{normalized}"
