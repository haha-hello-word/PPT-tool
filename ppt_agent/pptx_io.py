"""Write native PowerPoint objects and inspect the saved deck."""

from contextlib import contextmanager
from hashlib import sha256
from io import BytesIO
from typing import BinaryIO
import os
from pathlib import Path
from tempfile import NamedTemporaryFile

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from PIL import Image

from ppt_agent import layouts
from ppt_agent.media import Illustration
from ppt_agent.themes import THEMES
from ppt_agent.schemas import ChartSeries, DeckSnapshot, DeckSpec, ShapeSnapshot, SlideSnapshot
from ppt_agent.sources import SourceIndex, read_series, resolve_evidence


def _add_text(slide, item: layouts.TextBox, font_name: str):
    shape = slide.shapes.add_textbox(*item.position)
    shape.name = item.name
    frame = shape.text_frame
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0

    for index, line in enumerate(item.text.split("\n")):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.line_spacing = 1.2
        paragraph.space_before = paragraph.space_after = Pt(0)
        run = paragraph.add_run()
        run.text = line
        run.font.name = font_name
        run.font.size = Pt(item.font_size)
        run.font.bold = item.bold
        run.font.color.rgb = RGBColor(*item.color)
        east_asian_font = OxmlElement("a:ea")
        east_asian_font.set("typeface", font_name)
        run._r.get_or_add_rPr().append(east_asian_font)
    return shape


def _add_chart(slide, series: ChartSeries, theme, has_picture: bool, font_name: str) -> None:
    data = CategoryChartData()
    data.categories = series.categories
    data.add_series(series.unit, series.values)

    shape = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *layouts.chart_box(theme, has_picture), data)
    shape.name = "chart"
    chart = shape.chart
    chart.has_legend = False
    chart.series[0].format.fill.solid()
    chart.series[0].format.fill.fore_color.rgb = RGBColor(*theme.accent)
    chart.value_axis.has_title = True
    chart.value_axis.axis_title.text_frame.text = series.unit
    chart.category_axis.tick_labels.font.name = font_name


def _add_illustration(slide, spec, theme, artwork: Illustration, font_name: str) -> None:
    x, y, width, height = layouts.artwork_box(spec, theme)
    picture = BytesIO(artwork.png)
    with Image.open(picture) as raster:
        scale = min(width / raster.width, height / raster.height)
        actual_width, actual_height = round(raster.width * scale), round(raster.height * scale)
    picture.seek(0)
    shape = slide.shapes.add_picture(
        picture, x + (width - actual_width) // 2, y + (height - actual_height) // 2,
        width=actual_width, height=actual_height,
    )
    shape.name = "illustration"
    if artwork.credit:
        credit = layouts.TextBox(
            "image_credit", artwork.credit + " · 查看许可", layouts.credit_box(spec, theme), 9,
            layouts.COVER_MUTED if layouts.dark_cover(spec, theme) else theme.ink,
        )
        label = _add_text(slide, credit, font_name)
        label.text_frame.paragraphs[0].runs[0].hyperlink.address = artwork.source_url
    if artwork.source_url:
        slide.notes_slide.notes_text_frame.text = "\n".join(
            (artwork.label, artwork.credit, artwork.source_url, artwork.license_url)
        )


def build_deck(
    spec: DeckSpec, sources: SourceIndex, output: Path, *,
    images: dict[int, Illustration] | None = None, font_name: str = layouts.FONT_NAME,
) -> Path:
    if output.suffix.lower() != ".pptx":
        raise ValueError("输出文件必须使用 .pptx 扩展名")

    deck = Presentation()
    deck.slide_width = layouts.WIDTH
    deck.slide_height = layouts.HEIGHT
    theme = THEMES[spec.theme]
    images = images or {}
    for page, slide_spec in enumerate(spec.slides, 1):
        artwork = images.get(page)
        for reference in slide_spec.evidence:
            resolve_evidence(sources, reference)
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.background.fill.solid()
        cover = layouts.dark_cover(slide_spec, theme)
        slide.background.fill.fore_color.rgb = RGBColor(*(theme.cover_ink if cover else theme.background))
        for item in layouts.text_boxes(slide_spec, theme, artwork is not None):
            if item.text:
                _add_text(slide, item, font_name)
        if slide_spec.chart:
            _add_chart(slide, read_series(sources, slide_spec.chart), theme, artwork is not None, font_name)
        if artwork is not None:
            _add_illustration(slide, slide_spec, theme, artwork, font_name)

    with _pending_output(output) as temporary:
        deck.save(temporary)
    return output


@contextmanager
def _pending_output(output: Path):
    with NamedTemporaryFile(dir=output.parent, suffix=".pptx", delete=False) as stream:
        temporary = Path(stream.name)
    try:
        yield temporary
        os.replace(temporary, output)
    finally:
        temporary.unlink(missing_ok=True)


def _inspect_shape(shape) -> ShapeSnapshot:
    result = ShapeSnapshot(
        shape_id=shape.shape_id,
        name=shape.name,
        kind="other",
        bounds_emu=(shape.left, shape.top, shape.width, shape.height),
    )
    if shape.has_chart:
        result.kind = "chart"
        chart = shape.chart
        result.chart_type = chart.chart_type.name
        if chart.chart_type == XL_CHART_TYPE.COLUMN_CLUSTERED and len(chart.plots) == 1 and len(chart.series) == 1:
            current_series = chart.series[0]
            categories = [str(category.label) for category in chart.plots[0].categories]
            values = list(current_series.values)
            if categories and len(categories) == len(values) and None not in values:
                fill = current_series.format.fill
                if fill.type == MSO_FILL.SOLID and fill.fore_color.type == MSO_COLOR_TYPE.RGB:
                    result.color = tuple(fill.fore_color.rgb)
                result.chart_series = ChartSeries(
                    categories=categories, values=values, unit=current_series.name or "数值"
                )
    elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        result.kind = "picture"
        result.image_sha256 = sha256(shape.image.blob).hexdigest()
    elif shape.has_text_frame:
        result.kind = "text"
        result.text = shape.text_frame.text
        run = next((run for paragraph in shape.text_frame.paragraphs for run in paragraph.runs), None)
        if run is not None:
            result.font_name = run.font.name
            if run.font.color.type == MSO_COLOR_TYPE.RGB:
                result.color = tuple(run.font.color.rgb)
            if run.font.size is not None:
                result.font_size_pt = run.font.size.pt
    return result


def inspect_deck(path: Path | BinaryIO) -> DeckSnapshot:
    deck = Presentation(path)
    snapshot = DeckSnapshot(width_emu=deck.slide_width, height_emu=deck.slide_height, slides=[])
    for slide in deck.slides:
        background = slide.background.fill
        color = None
        if background.type == MSO_FILL.SOLID and background.fore_color.type == MSO_COLOR_TYPE.RGB:
            color = tuple(background.fore_color.rgb)
        shapes = []
        for shape in slide.shapes:
            state = _inspect_shape(shape)
            if state.image_sha256:
                snapshot._images.setdefault(state.image_sha256, shape.image.blob)
            shapes.append(state)
        snapshot.slides.append(SlideSnapshot(slide_id=slide.slide_id, shapes=shapes, background=color))
    return snapshot
