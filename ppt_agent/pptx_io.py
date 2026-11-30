"""Write native PowerPoint objects and inspect the saved deck."""

from contextlib import contextmanager
from dataclasses import replace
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
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from PIL import Image

from ppt_agent import layouts
from ppt_agent.media import Illustration
from ppt_agent.themes import THEMES
from ppt_agent.templates import BODY_TYPES, clear_example_slides, open_template, select_layout
from ppt_agent.schemas import ChartSeries, DeckSnapshot, DeckSpec, ShapeSnapshot, SlideSnapshot
from ppt_agent.sources import SourceIndex, read_series, resolve_evidence


def set_run_family(run, family: str) -> None:
    properties = run.get_or_add_rPr()
    properties.get_or_add_latin().set("typeface", family)
    east_asian = properties.find(qn("a:ea"))
    if east_asian is None:
        east_asian = OxmlElement("a:ea")
        properties.insert_element_before(east_asian, "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:extLst")
    east_asian.set("typeface", family)


def _add_text(slide, item: layouts.TextBox, font_name: str | None, *, placeholder=None, standard_spacing=False):
    shape = placeholder if placeholder is not None else slide.shapes.add_textbox(*item.position)
    shape.name = item.name
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    if placeholder is None or standard_spacing:
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0

    for index, line in enumerate(item.text.split("\n")):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        if placeholder is None or standard_spacing:
            paragraph.line_spacing = 1.2
            paragraph.space_before = paragraph.space_after = Pt(0)
        run = paragraph.add_run()
        run.text = line
        if font_name is not None:
            set_run_family(run._r, font_name)
        run.font.size = Pt(item.font_size)
        if placeholder is None:
            run.font.bold = item.bold
            run.font.color.rgb = RGBColor(*item.color)
    return shape


def _add_chart(slide, series: ChartSeries, theme, has_picture: bool, font_name: str | None, *,
               position=None, use_native_theme=False) -> None:
    data = CategoryChartData()
    data.categories = series.categories
    data.add_series(series.unit, series.values)

    shape = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *(position or layouts.chart_box(theme, has_picture)), data)
    shape.name = "chart"
    chart = shape.chart
    chart.has_legend = False
    if not use_native_theme:
        chart.series[0].format.fill.solid()
        chart.series[0].format.fill.fore_color.rgb = RGBColor(*theme.accent)
    chart.value_axis.has_title = True
    chart.value_axis.axis_title.text_frame.text = series.unit
    if font_name is not None:
        chart.category_axis.tick_labels.font.name = font_name


def _add_illustration(
    slide, spec, theme, artwork: Illustration, font_name: str | None, *, scale_bounds=lambda x: x, ink=None,
) -> None:
    x, y, width, height = scale_bounds(layouts.artwork_box(spec, theme))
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
            "image_credit", artwork.credit + " · 查看许可", scale_bounds(layouts.credit_box(spec, theme)), 9,
            ink or (layouts.COVER_MUTED if layouts.dark_cover(spec, theme) else theme.ink),
        )
        label = _add_text(slide, credit, font_name)
        label.text_frame.paragraphs[0].runs[0].hyperlink.address = artwork.source_url
    if artwork.source_url:
        slide.notes_slide.notes_text_frame.text = "\n".join(
            (artwork.label, artwork.credit, artwork.source_url, artwork.license_url)
        )


def build_deck(
    spec: DeckSpec, sources: SourceIndex, output: Path, *,
    images: dict[int, Illustration] | None = None, font_name: str | None = layouts.FONT_NAME,
    template: bytes | None = None, standard_pages: set[int] | None = None,
    font_sizes: dict[tuple[int, str], int] | None = None,
) -> Path:
    if output.suffix.lower() != ".pptx":
        raise ValueError("输出文件必须使用 .pptx 扩展名")

    if template is None:
        deck = Presentation()
        deck.slide_width = layouts.WIDTH
        deck.slide_height = layouts.HEIGHT
    else:
        deck = open_template(template)
        clear_example_slides(deck)

    def scale_bounds(bounds):
        return tuple(
            round(value * scale)
            for value, scale in zip(bounds, (deck.slide_width / layouts.WIDTH, deck.slide_height / layouts.HEIGHT) * 2)
        )
    theme = THEMES[spec.theme]
    images = images or {}
    font_sizes = font_sizes or {}
    standard_pages = standard_pages or set()
    for page, slide_spec in enumerate(spec.slides, 1):
        artwork = images.get(page)
        for reference in slide_spec.evidence:
            resolve_evidence(sources, reference)
        has_picture = artwork is not None
        slide_layout = select_layout(deck, slide_spec.layout, has_picture) if template is not None else deck.slide_layouts[6]
        slide = deck.slides.add_slide(slide_layout)
        standard = page in standard_pages
        items = [item for item in layouts.text_boxes(slide_spec, theme, has_picture) if item.text]
        chart_position = scale_bounds(layouts.chart_box(theme, has_picture))
        if template is None:
            slide.background.fill.solid()
            cover = layouts.dark_cover(slide_spec, theme)
            slide.background.fill.fore_color.rgb = RGBColor(*(theme.cover_ink if cover else theme.background))
            ink = None
            slots = [(item, None) for item in items]
        else:
            if slide_spec.chart and not has_picture and not standard:
                chart_position = _native_chart_position(slide, deck) or chart_position
            parked = [chart_position] if slide_spec.chart else []
            if has_picture:
                parked += [scale_bounds(layouts.artwork_box(slide_spec, theme)), scale_bounds(layouts.credit_box(slide_spec, theme))]
            ink = _template_ink(slide)
            slots = _place_template_items(slide, items, parked, scale_bounds, deck, ink, standard=standard)
            used = {shape.shape_id for _, shape in slots if shape is not None}
            for shape in list(slide.placeholders):
                if shape.shape_id not in used:
                    shape.element.getparent().remove(shape.element)
        for item, placeholder in slots:
            if (page, item.name) in font_sizes:
                item = replace(item, font_size=font_sizes[page, item.name])
            _add_text(slide, item, font_name, placeholder=placeholder, standard_spacing=standard)
        if slide_spec.chart:
            _add_chart(slide, read_series(sources, slide_spec.chart), theme, has_picture, font_name,
                       position=chart_position, use_native_theme=template is not None)
        if has_picture:
            _add_illustration(slide, slide_spec, theme, artwork, font_name, scale_bounds=scale_bounds, ink=ink)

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


def _east_asian_family(run) -> str:
    family = run._r.get_or_add_rPr().find(qn("a:ea"))
    return family.get("typeface", "") if family is not None else ""


def _slide_background(slide):
    for source in (slide, slide.slide_layout, slide.slide_layout.slide_master):
        fills = source.element.xpath("./p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr")
        if fills:
            return tuple(bytes.fromhex(fills[0].get("val")))
    return None


def _template_ink(slide):
    background = _slide_background(slide)
    return layouts.COVER_TEXT if background and sum(background) / 3 < 115 else (23, 40, 64)


def _native_chart_position(slide, deck):
    for shape in slide.placeholders:
        if shape.placeholder_format.type == PP_PLACEHOLDER.CHART:
            x, y, width, height = shape.left, shape.top, shape.width, shape.height
            if (0 <= x and 0 <= y and width > 0 and height > 0 and
                x + width <= deck.slide_width and y + height <= deck.slide_height):
                return x, y, width, height
    return None


def _place_template_items(slide, items, parked, scale, deck, ink, *, standard=False):
    """Fill compatible native placeholders, falling back to a safe content rectangle."""
    body = sorted(
        (shape for shape in slide.placeholders if shape.placeholder_format.type in BODY_TYPES),
        key=lambda shape: (shape.left, shape.top),
    )
    title = slide.shapes.title
    chosen = [scale(item.position) for item in items]
    placements = []

    def intersects(first, second):
        a, b, w, h = first
        x, y, u, v = second
        return a < x + u and x < a + w and b < y + v and y < b + h

    for index, item in enumerate(items):
        shape = title if item.name == "title" else body.pop(0) if body else None
        fallback = replace(item, position=chosen[index], color=ink)
        if shape is not None:
            bounds = shape.left, shape.top, shape.width, shape.height
            left, top, width, height = bounds
            others = parked + chosen[:index] + chosen[index + 1:]
            if (not standard and 0 <= left and 0 <= top and width > 0 and height > 0 and left + width <= deck.slide_width
                and top + height <= deck.slide_height and not any(intersects(bounds, other) for other in others)):
                chosen[index] = bounds
                placements.append((item, shape))
                continue
            # The placeholder style can still be used at the fallback geometry.
            shape.left, shape.top, shape.width, shape.height = chosen[index]
        placements.append((fallback, shape))
    return placements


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
        runs = [run for paragraph in shape.text_frame.paragraphs for run in paragraph.runs]
        if runs:
            result.font_families = sorted({
                family
                for run in runs
                for family in (run.font.name or "", _east_asian_family(run))
            })
            run = runs[0]
            result.font_name = run.font.name
            if run.font.fill.type == MSO_FILL.SOLID and run.font.color.type == MSO_COLOR_TYPE.RGB:
                result.color = tuple(run.font.color.rgb)
            if run.font.size is not None:
                result.font_size_pt = run.font.size.pt
    return result


def inspect_deck(path: Path | BinaryIO) -> DeckSnapshot:
    deck = Presentation(path)
    snapshot = DeckSnapshot(width_emu=deck.slide_width, height_emu=deck.slide_height, slides=[])
    for slide in deck.slides:
        color = _slide_background(slide)
        shapes = []
        for shape in slide.shapes:
            state = _inspect_shape(shape)
            if state.image_sha256:
                snapshot._images.setdefault(state.image_sha256, shape.image.blob)
            shapes.append(state)
        snapshot.slides.append(SlideSnapshot(slide_id=slide.slide_id, shapes=shapes, background=color))
    return snapshot
