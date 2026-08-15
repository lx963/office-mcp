"""Pydantic schemas forming the public MCP contract."""

from __future__ import annotations

from typing import Annotated, Literal

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator


class ContractModel(BaseModel):
    model_config = ConfigDict(extra="forbid", populate_by_name=True)


class WordStatus(ContractModel):
    supported_platform: bool
    word_registered: bool
    word_running: bool
    word_provider: Literal["wps", "microsoft_word"] | None = None
    available_word_providers: list[Literal["wps", "microsoft_word"]] = Field(
        default_factory=list
    )
    word_version: str | None = None
    office_product: str | None = None
    office_platform: str | None = None
    active_document_id: str | None = None
    active_document_name: str | None = None
    message: str


class DocumentRef(ContractModel):
    document_id: str
    name: str
    path: str | None = None
    active: bool = False
    read_only: bool = False
    saved: bool = False
    owned_by_server: bool = False
    snapshot_token: str


class DocumentList(ContractModel):
    documents: list[DocumentRef]


class RangeLocator(ContractModel):
    document_id: str
    story: str = "main"
    start: int = Field(ge=0)
    end: int = Field(ge=0)
    text_sha256: str
    text_preview: str = ""

    @model_validator(mode="after")
    def validate_range(self) -> "RangeLocator":
        if self.end < self.start:
            raise ValueError("locator end must be greater than or equal to start")
        return self


class TextFormat(ContractModel):
    font_name: str | None = None
    font_size: float | None = Field(default=None, gt=0, le=300)
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    strike_through: bool | None = None
    color_hex: str | None = None

    @field_validator("color_hex")
    @classmethod
    def validate_color(cls, value: str | None) -> str | None:
        if value is None:
            return None
        normalized = value.removeprefix("#").upper()
        if len(normalized) != 6 or any(ch not in "0123456789ABCDEF" for ch in normalized):
            raise ValueError("color_hex must be a six-digit RGB value")
        return f"#{normalized}"


class ParagraphFormat(ContractModel):
    style: str | None = None
    alignment: Literal["left", "center", "right", "justify"] | None = None
    line_spacing: float | None = Field(default=None, gt=0, le=12)
    space_before: float | None = Field(default=None, ge=0, le=500)
    space_after: float | None = Field(default=None, ge=0, le=500)
    left_indent: float | None = Field(default=None, ge=-500, le=2000)
    right_indent: float | None = Field(default=None, ge=-500, le=2000)
    first_line_indent: float | None = Field(default=None, ge=-500, le=2000)
    keep_with_next: bool | None = None
    page_break_before: bool | None = None
    list_mode: Literal["none", "bullet", "number"] | None = None


class BlockFormatting(ContractModel):
    style: str | None = None
    alignment: str | None = None
    font_name: str | None = None
    font_size: float | None = None
    bold: bool | None = None
    italic: bool | None = None


class TableCell(ContractModel):
    row: int
    column: int
    text: str


class DocumentBlock(ContractModel):
    kind: Literal[
        "paragraph",
        "table",
        "image",
        "section",
        "header",
        "footer",
        "footnote",
        "endnote",
        "field",
        "toc",
    ]
    locator: RangeLocator | None = None
    text: str | None = None
    formatting: BlockFormatting | None = None
    cells: list[TableCell] | None = None
    metadata: dict[str, str | int | float | bool | None] = Field(default_factory=dict)


class DocumentSnapshot(ContractModel):
    document: DocumentRef
    title: str | None = None
    author: str | None = None
    page_count: int | None = None
    word_count: int | None = None
    character_count: int | None = None
    blocks: list[DocumentBlock]
    next_cursor: str | None = None


class FindMatch(ContractModel):
    locator: RangeLocator
    ordinal: int


class FindResult(ContractModel):
    document: DocumentRef
    matches: list[FindMatch]
    next_cursor: str | None = None


class PositionSelector(ContractModel):
    type: Literal["document_start", "document_end", "selection"]


class RangeSelector(ContractModel):
    type: Literal["range"]
    locator: RangeLocator


class FindSelector(ContractModel):
    type: Literal["find"]
    query: str = Field(min_length=1)
    occurrence: int = Field(default=1, ge=1, le=10000)
    match_case: bool = False
    whole_word: bool = False
    wildcards: bool = False


TargetSelector = Annotated[
    PositionSelector | RangeSelector | FindSelector,
    Field(discriminator="type"),
]


class InsertTextEdit(ContractModel):
    type: Literal["insert_text"]
    target: TargetSelector
    text: str
    mode: Literal["before", "after", "replace"] = "replace"


class ReplaceTextEdit(ContractModel):
    type: Literal["replace_text"]
    query: str = Field(min_length=1)
    replacement: str
    match_case: bool = False
    whole_word: bool = False
    wildcards: bool = False
    max_replacements: int = Field(default=1, ge=1, le=10000)


class DeleteRangeEdit(ContractModel):
    type: Literal["delete_range"]
    target: TargetSelector


class FormatTextEdit(ContractModel):
    type: Literal["format_text"]
    target: TargetSelector
    format: TextFormat


class FormatParagraphEdit(ContractModel):
    type: Literal["format_paragraph"]
    target: TargetSelector
    format: ParagraphFormat


class InsertTableEdit(ContractModel):
    type: Literal["insert_table"]
    target: TargetSelector
    rows: int = Field(ge=1, le=500)
    columns: int = Field(ge=1, le=63)
    data: list[list[str]] | None = None
    style: str | None = None
    autofit: Literal["fixed", "content", "window"] = "window"
    header_row: bool = False


class SetTableCellEdit(ContractModel):
    type: Literal["set_table_cell"]
    table_index: int = Field(ge=1)
    row: int = Field(ge=1)
    column: int = Field(ge=1)
    text: str


class FormatTableEdit(ContractModel):
    type: Literal["format_table"]
    table_index: int = Field(ge=1)
    style: str | None = None
    autofit: Literal["fixed", "content", "window"] | None = None
    header_row: bool | None = None


class InsertImageEdit(ContractModel):
    type: Literal["insert_image"]
    target: TargetSelector
    path: str
    width_points: float | None = Field(default=None, gt=0, le=4000)
    height_points: float | None = Field(default=None, gt=0, le=4000)
    alt_text: str | None = None
    caption: str | None = None


class InsertHyperlinkEdit(ContractModel):
    type: Literal["insert_hyperlink"]
    target: TargetSelector
    address: str
    display_text: str | None = None
    tooltip: str | None = None


class SetHeaderFooterEdit(ContractModel):
    type: Literal["set_header_footer"]
    section_index: int = Field(ge=1)
    kind: Literal["header", "footer"]
    variant: Literal["primary", "first_page", "even_pages"] = "primary"
    text: str
    link_to_previous: bool = False


class InsertBreakEdit(ContractModel):
    type: Literal["insert_break"]
    target: TargetSelector
    break_type: Literal["page", "section_next", "section_continuous", "section_even", "section_odd"]


class SetPageLayoutEdit(ContractModel):
    type: Literal["set_page_layout"]
    section_index: int = Field(ge=1)
    orientation: Literal["portrait", "landscape"] | None = None
    top_margin: float | None = Field(default=None, ge=0, le=1000)
    bottom_margin: float | None = Field(default=None, ge=0, le=1000)
    left_margin: float | None = Field(default=None, ge=0, le=1000)
    right_margin: float | None = Field(default=None, ge=0, le=1000)
    header_distance: float | None = Field(default=None, ge=0, le=1000)
    footer_distance: float | None = Field(default=None, ge=0, le=1000)


class InsertTocEdit(ContractModel):
    type: Literal["insert_toc"]
    target: TargetSelector
    upper_heading_level: int = Field(default=1, ge=1, le=9)
    lower_heading_level: int = Field(default=3, ge=1, le=9)
    hyperlinks: bool = True

    @model_validator(mode="after")
    def validate_levels(self) -> "InsertTocEdit":
        if self.lower_heading_level < self.upper_heading_level:
            raise ValueError("lower_heading_level must be >= upper_heading_level")
        return self


class UpdateTocEdit(ContractModel):
    type: Literal["update_toc"]
    toc_index: int | None = Field(default=None, ge=1)


class AddNoteEdit(ContractModel):
    type: Literal["add_note"]
    target: TargetSelector
    note_kind: Literal["footnote", "endnote"] = "footnote"
    text: str


class InsertFieldEdit(ContractModel):
    type: Literal["insert_field"]
    target: TargetSelector
    field_type: Literal["date", "time", "page", "numpages", "filename", "author", "title", "ref", "seq"]
    argument: str | None = None


class InsertCaptionEdit(ContractModel):
    type: Literal["insert_caption"]
    target: TargetSelector
    label: Literal["figure", "table", "equation"] = "figure"
    title: str = ""
    position: Literal["above", "below"] = "below"


class UpdateFieldsEdit(ContractModel):
    type: Literal["update_fields"]
    scope: Literal["main", "all_stories"] = "all_stories"


EditOperation = Annotated[
    InsertTextEdit
    | ReplaceTextEdit
    | DeleteRangeEdit
    | FormatTextEdit
    | FormatParagraphEdit
    | InsertTableEdit
    | SetTableCellEdit
    | FormatTableEdit
    | InsertImageEdit
    | InsertHyperlinkEdit
    | SetHeaderFooterEdit
    | InsertBreakEdit
    | SetPageLayoutEdit
    | InsertTocEdit
    | UpdateTocEdit
    | AddNoteEdit
    | InsertFieldEdit
    | InsertCaptionEdit
    | UpdateFieldsEdit,
    Field(discriminator="type"),
]


class ChangeSummary(ContractModel):
    operation_index: int
    operation_type: str
    description: str
    affected_count: int = 1


class ApplyEditsResult(ContractModel):
    document: DocumentRef
    dry_run: bool
    batch_id: str | None = None
    changes: list[ChangeSummary]
    warnings: list[str] = Field(default_factory=list)


class SaveResult(ContractModel):
    document: DocumentRef
    path: str
    format: str


class ExportResult(ContractModel):
    document: DocumentRef
    output_path: str


class CloseResult(ContractModel):
    document_id: str
    closed: bool
    application_quit: bool = False


class UndoResult(ContractModel):
    document: DocumentRef
    undone_batch_id: str
