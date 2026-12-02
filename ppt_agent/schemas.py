"""Contracts for the generation and readback workflow."""

from typing import Annotated, Literal, Self

from pydantic import BaseModel, ConfigDict, Field, FiniteFloat, PrivateAttr, StringConstraints, model_validator

from ppt_agent.themes import RGB, ThemeName

Text = Annotated[str, StringConstraints(strip_whitespace=True, min_length=1)]


class Contract(BaseModel):
    model_config = ConfigDict(extra="forbid")


class SourceRef(Contract):
    material_id: Text
    sha256: Annotated[str, StringConstraints(pattern=r"^[0-9a-f]{64}$")]
    first_line: int = Field(ge=1)
    last_line: int = Field(ge=1)

    @model_validator(mode="after")
    def validate_line_order(self) -> Self:
        if self.last_line < self.first_line:
            raise ValueError("来源行号区间无效")
        return self


class ChartBinding(Contract):
    material_id: Text
    category_column: Text
    value_column: Text
    unit: Text

    @model_validator(mode="after")
    def validate_columns(self) -> Self:
        if self.category_column == self.value_column:
            raise ValueError("类别列和数值列必须不同")
        return self


class ChartSeries(Contract):
    categories: list[Text] = Field(min_length=1)
    values: list[FiniteFloat] = Field(min_length=1)
    unit: Text

    @model_validator(mode="after")
    def validate_length(self) -> Self:
        if len(self.categories) != len(self.values):
            raise ValueError("类别和数值数量必须一致")
        return self


class SlideSpec(Contract):
    layout: Literal["cover", "bullets", "two_columns", "column_chart"]
    title: Text
    body: list[Text] = Field(default_factory=list, max_length=6)
    right_body: list[Text] = Field(default_factory=list, max_length=6)
    chart: ChartBinding | None = None
    evidence: list[SourceRef] = Field(default_factory=list)

    @model_validator(mode="after")
    def validate_layout(self) -> Self:
        if (self.layout == "column_chart") != (self.chart is not None):
            raise ValueError("柱状图布局必须绑定 CSV，其他布局只接受文字")
        if bool(self.right_body) != (self.layout == "two_columns"):
            raise ValueError("双栏布局必须包含右栏文字")
        if self.layout in {"bullets", "two_columns"} and not self.body:
            raise ValueError("要点或双栏布局必须包含正文")
        return self


class DeckSpec(Contract):
    theme: ThemeName = "course"
    slides: list[SlideSpec] = Field(min_length=4, max_length=10)


class ShapeSnapshot(Contract):
    shape_id: int
    name: str
    kind: Literal["text", "chart", "picture", "media", "other"]
    bounds_emu: tuple[int, int, int, int]
    text: str | None = None
    font_name: str | None = None
    font_families: list[str] = Field(default_factory=list)
    font_size_pt: float | None = None
    run_font_sizes: list[int] = Field(default_factory=list)
    color: RGB | None = None
    image_sha256: str | None = None
    chart_type: str | None = None
    chart_series: ChartSeries | None = None
    chart_background: RGB | None = None


class SlideSnapshot(Contract):
    slide_id: int
    shapes: list[ShapeSnapshot]
    background: RGB | None = None
    _background_image: bytes | None = PrivateAttr(default=None)
    _master_art: list = PrivateAttr(default_factory=list)
    _slide_art: dict[int, list] = PrivateAttr(default_factory=dict)


class DeckSnapshot(Contract):
    width_emu: int
    height_emu: int
    slides: list[SlideSnapshot]
    _images: dict[str, bytes] = PrivateAttr(default_factory=dict)


SHA256 = Annotated[str, StringConstraints(pattern=r"^[0-9a-f]{64}$")]
EditField = Literal["text", "font_families", "run_font_sizes", "left", "top", "width", "height", "chart_series"]
Bounds = tuple[int, int, int, int]
GEOMETRY_FIELDS = ("left", "top", "width", "height")


class ObjectRef(Contract):
    slide_id: int = Field(gt=0)
    shape_id: int = Field(gt=0)

    @property
    def key(self) -> tuple[int, int]:
        return self.slide_id, self.shape_id


class EditScope(Contract):
    target: ObjectRef
    fields: set[EditField] = Field(min_length=1)


class ReplaceText(Contract):
    op: Literal["replace_text"]
    target: ObjectRef
    old_text: Annotated[str, StringConstraints(min_length=1)]
    new_text: str

    @model_validator(mode="after")
    def validate_replacement(self) -> Self:
        if self.old_text == self.new_text:
            raise ValueError("新旧文字相同")
        if any(character in self.new_text for character in "\n\r\t"):
            raise ValueError("替换文字须保留原有段落结构")
        return self


class MoveResize(Contract):
    op: Literal["move_resize"]
    target: ObjectRef
    expected_bounds: Bounds
    left: int | None = None
    top: int | None = None
    width: int | None = Field(default=None, gt=0)
    height: int | None = Field(default=None, gt=0)

    def changes(self) -> dict[str, int]:
        return {field: value for field in GEOMETRY_FIELDS if (value := getattr(self, field)) is not None}

    @model_validator(mode="after")
    def validate_changes(self) -> Self:
        previous = dict(zip(GEOMETRY_FIELDS, self.expected_bounds, strict=True))
        if not self.changes() or any(previous[field] == value for field, value in self.changes().items()):
            raise ValueError("位置补丁须指定发生变化的字段")
        return self


class UpdateChart(Contract):
    op: Literal["update_chart_from_csv"]
    target: ObjectRef
    expected_series: ChartSeries
    binding: ChartBinding


class SetFont(Contract):
    op: Literal["set_font"]
    target: ObjectRef
    expected_families: list[str]
    family: Annotated[str, StringConstraints(strip_whitespace=True, min_length=1, max_length=127)]


FontSize = Annotated[int, Field(ge=100, le=400000)]


class SetFontSizes(Contract):
    op: Literal["set_font_sizes"]
    target: ObjectRef
    expected_sizes: list[FontSize] = Field(min_length=1)
    sizes: list[FontSize] = Field(min_length=1)

    @model_validator(mode="after")
    def validate_sizes(self) -> Self:
        if len(self.sizes) != len(self.expected_sizes) or self.sizes == self.expected_sizes:
            raise ValueError("字号调整须保留原有文字片段，并至少改变一个片段的字号。")
        return self


EditOperation = Annotated[ReplaceText | MoveResize | UpdateChart | SetFont | SetFontSizes, Field(discriminator="op")]


class Patch(Contract):
    base_version_id: Text
    base_sha256: SHA256
    allowed: list[EditScope] = Field(min_length=1)
    operations: list[EditOperation] = Field(min_length=1)


class TemplateApplication(Contract):
    base_version_id: Text
    base_sha256: SHA256
    template_name: Text


class PictureInsertion(Contract):
    base_version_id: Text
    base_sha256: SHA256
    target: ObjectRef
    picture_name: Text


class CandidateRevision(Contract):
    base_version_id: Text
    base_sha256: SHA256
    original: Patch | TemplateApplication | PictureInsertion
    movements: list[MoveResize] = Field(min_length=1)


class Change(Contract):
    target: ObjectRef
    field: EditField
    before: str | int | ChartSeries | list[str] | list[int]
    after: str | int | ChartSeries | list[str] | list[int]


class CheckReport(Contract):
    changes: list[Change]
    changed_parts: list[str]
    unverified: list[str] = Field(default_factory=list)
    summary: str = ""


class Brief(Contract):
    topic: Text
    audience: Text
    minutes: int = Field(ge=1, le=90)
    slide_count: int = Field(ge=4, le=10)


class OutlineItem(Contract):
    title: Text
    message: Text
    points: list[Text] = Field(default_factory=list, max_length=6)


class Outline(Contract):
    slides: list[OutlineItem] = Field(min_length=4, max_length=10)
    missing: list[Text] = Field(default_factory=list)


class OutlinePageAdvice(Contract):
    title: Text
    message: Text
    points: list[Text] = Field(max_length=6)
    image_query: str = Field(default="", max_length=120)


class PatchProposal(Contract):
    operations: list[EditOperation] = Field(min_length=1)


class Finding(Contract):
    code: Literal["overflow", "out_of_bounds", "overlap"]
    slide_id: int
    shape_id: int
    excess: float
    unit: Literal["px", "EMU", "EMU²"]


class SlideRevision(Contract):
    page: int = Field(ge=1)
    slide: SlideSpec


class DeckRepair(Contract):
    revisions: list[SlideRevision] = Field(min_length=1)

 
class VisualQuery(Contract):
    query: Annotated[str, StringConstraints(strip_whitespace=True, min_length=1, max_length=150)]


class ImageObservation(Contract):
    material_id: Text
    description: Text


class ImageObservations(Contract):
    observations: list[ImageObservation] = Field(min_length=1, max_length=6)



class TemplateRanking(Contract):
    ids: list[Text] = Field(min_length=1, max_length=12)


class TemplateCategoryRecommendation(Contract):
    category: Text
    reason: Text = Field(max_length=160)
