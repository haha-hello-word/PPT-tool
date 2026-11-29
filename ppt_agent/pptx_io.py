"""Write native PowerPoint objects and inspect the saved deck."""

from contextlib import contextmanager
from typing import BinaryIO
import os
from pathlib import Path
from tempfile import NamedTemporaryFile

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from ppt_agent import layouts
from ppt_agent.schemas import ChartSeries, DeckSnapshot, DeckSpec, ShapeSnapshot, SlideSnapshot
from ppt_agent.sources import SourceIndex, read_series, resolve_evidence


def _add_text(slide, item: layouts.TextBox) -> None:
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
        run.font.name = layouts.FONT_NAME
        run.font.size = Pt(item.font_size)
        run.font.color.rgb = RGBColor(*item.color)
        east_asian_font = OxmlElement("a:ea")
        east_asian_font.set("typeface", layouts.FONT_NAME)
        run._r.get_or_add_rPr().append(east_asian_font)


def _add_chart(slide, series: ChartSeries) -> None:
    data = CategoryChartData()
    data.categories = series.categories
    data.add_series(series.unit, series.values)

    shape = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *layouts.CHART_BOX, data)
    shape.name = "chart"
    chart = shape.chart
    chart.has_legend = False
    chart.series[0].format.fill.solid()
    chart.series[0].format.fill.fore_color.rgb = RGBColor(32, 103, 173)
    chart.value_axis.has_title = True
    chart.value_axis.axis_title.text_frame.text = series.unit
    chart.category_axis.tick_labels.font.name = layouts.FONT_NAME


def build_deck(spec: DeckSpec, sources: SourceIndex, output: Path) -> Path:
    if output.suffix.lower() != ".pptx":
        raise ValueError("输出文件必须使用 .pptx 扩展名")

    deck = Presentation()
    deck.slide_width = layouts.WIDTH
    deck.slide_height = layouts.HEIGHT
    for slide_spec in spec.slides:
        for reference in slide_spec.evidence:
            resolve_evidence(sources, reference)
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor(*layouts.BACKGROUND)
        for item in layouts.text_boxes(slide_spec):
            if item.text:
                _add_text(slide, item)
        if slide_spec.chart:
            _add_chart(slide, read_series(sources, slide_spec.chart))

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
                result.chart_series = ChartSeries(
                    categories=categories, values=values, unit=current_series.name or "数值"
                )
    elif shape.has_text_frame:
        result.kind = "text"
        result.text = shape.text_frame.text
        run = next((run for paragraph in shape.text_frame.paragraphs for run in paragraph.runs), None)
        if run is not None:
            result.font_name = run.font.name
            if run.font.size is not None:
                result.font_size_pt = run.font.size.pt
    return result


def inspect_deck(path: Path | BinaryIO) -> DeckSnapshot:
    deck = Presentation(path)
    return DeckSnapshot(
        width_emu=deck.slide_width,
        height_emu=deck.slide_height,
        slides=[
            SlideSnapshot(slide_id=slide.slide_id, shapes=[_inspect_shape(shape) for shape in slide.shapes])
            for slide in deck.slides
        ],
    )
