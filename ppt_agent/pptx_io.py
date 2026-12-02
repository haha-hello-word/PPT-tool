"""Write native PowerPoint objects and inspect the saved deck."""

from contextlib import contextmanager
from copy import deepcopy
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

from PIL import Image, ImageStat

from ppt_agent import layouts
from ppt_agent.media import Illustration
from ppt_agent.template_design import (
    ART_PREFIX, apply_visuals, copy_image_links, is_closing_title, is_embedded_picture, match_slots, reference_slide,
    reuse_text_shape, sample_run,
)
from ppt_agent.template_preview import background_design, shape_art, theme_palette
from ppt_agent.themes import THEMES
from ppt_agent.templates import BODY_TYPES, clear_example_slides, open_template, select_layout
from ppt_agent.text_sizes import text_run_sizes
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


def _add_text(slide, item: layouts.TextBox, font_name: str | None, *, placeholder=None, standard_spacing=False,
              sample=None, size_override=False):
    shape = placeholder if placeholder is not None else slide.shapes.add_textbox(*item.position)
    if placeholder is not None:
        slide.shapes._spTree.remove(shape.element)
        slide.shapes._spTree.insert_element_before(shape.element, "p:extLst")
    shape.name = item.name
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    if placeholder is None or standard_spacing:
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    p_props, run_props = sample_run(sample) if sample is not None else (None, None)

    for index, line in enumerate(item.text.split("\n")):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        if p_props is not None:
            previous = paragraph._p.pPr
            if previous is not None:
                paragraph._p.remove(previous)
            copied = deepcopy(p_props)
            copy_image_links(copied, sample, slide)
            paragraph._p.insert(0, copied)
        if placeholder is None or standard_spacing:
            paragraph.line_spacing = 1.2
            paragraph.space_before = paragraph.space_after = Pt(0)
        run = paragraph.add_run()
        run.text = line
        if run_props is not None:
            copied = deepcopy(run_props)
            copy_image_links(copied, sample, slide)
            run._r.insert(0, copied)
        if font_name is not None:
            set_run_family(run._r, font_name)
        if run.font.size is None or size_override:
            run.font.size = Pt(item.font_size)
        if placeholder is None:
            run.font.bold = item.bold
            run.font.color.rgb = RGBColor(*item.color)
    return shape


def _add_chart(slide, series: ChartSeries, theme, has_picture: bool, font_name: str | None, *,
               position=None, palette=None) -> None:
    data = CategoryChartData()
    data.categories = series.categories
    data.add_series(series.unit, series.values)

    shape = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *(position or layouts.chart_box(theme, has_picture)), data)
    shape.name = "chart"
    chart = shape.chart
    chart.has_legend = False
    accent = (palette or {}).get("accent1") or theme.accent
    if sum(accent) > 640:
        accent = theme.accent
    chart.series[0].format.fill.solid()
    chart.series[0].format.fill.fore_color.rgb = RGBColor(*accent)
    if palette is not None:
        background, _ = background_design(slide, palette)
        color = background if background and sum(background) > 575 else (248, 250, 253)
        properties = OxmlElement("c:spPr")
        fill = OxmlElement("a:solidFill")
        rgb = OxmlElement("a:srgbClr")
        rgb.set("val", bytes(color).hex().upper())
        fill.append(rgb)
        properties.append(fill)
        chart._chartSpace.insert_element_before(properties, "c:txPr", "c:externalData", "c:printSettings", "c:extLst")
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
        frame = slide.notes_slide.notes_text_frame
        if frame is not None:
            frame.text = "\n\n".join(filter(None, (
                frame.text, "\n".join((artwork.label, artwork.credit, artwork.source_url, artwork.license_url)),
            )))


def build_deck(
    spec: DeckSpec, sources: SourceIndex, output: Path, *,
    images: dict[int, Illustration] | None = None, font_name: str | None = layouts.FONT_NAME,
    template: bytes | None = None, standard_pages: set[int] | None = None,
    font_sizes: dict[tuple[int, str], int] | None = None, presentation_examples=(),
) -> Path:
    if output.suffix.lower() != ".pptx":
        raise ValueError("输出文件必须使用 .pptx 扩展名")

    if template is None:
        deck = Presentation()
        deck.slide_width = layouts.WIDTH
        deck.slide_height = layouts.HEIGHT
    else:
        deck = open_template(template)
    examples = list(deck.slides) if template is not None else []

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
        source_urls = []
        for reference in slide_spec.evidence:
            resolve_evidence(sources, reference)
            if url := sources[reference.material_id].source_url:
                source_urls.append(url)
        has_picture = artwork is not None
        role = slide_spec.layout
        if role == "bullets" and page == len(spec.slides) and is_closing_title(slide_spec.title):
            role = "closing"
        reference = reference_slide(examples, deck, page, role, has_picture=has_picture)
        if reference is not None:
            slide_layout = reference.slide_layout
        else:
            slide_layout = select_layout(deck, slide_spec.layout, has_picture) if template is not None else deck.slide_layouts[6]
        slide = deck.slides.add_slide(slide_layout)
        notes = []
        if source_urls:
            notes.append("本页联网资料\n" + "\n".join(dict.fromkeys(source_urls)))
        if page == 1 and presentation_examples:
            notes.append("版式及公开演示参考\n" + "\n".join(f"{item.title}\n{item.url}" for item in presentation_examples))
        if notes and (frame := slide.notes_slide.notes_text_frame) is not None:
            frame.text = "\n\n".join(notes)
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
            samples = (match_slots(reference, deck, items, [scale_bounds(item.position) for item in items], parked)
                       if reference is not None and not standard else [None] * len(items))
            protected = parked + [
                (sample.left, sample.top, sample.width, sample.height) if sample is not None else scale_bounds(item.position)
                for sample, item in zip(samples, items, strict=True)
            ]
            apply_visuals(reference, slide, {shape.shape_id for shape in samples if shape is not None},
                          protected=protected, canvas=(deck.slide_width, deck.slide_height))
            ink = _template_ink(slide, deck)
            if any(sample is not None for sample in samples):
                slots = []
                for item, sample in zip(items, samples, strict=True):
                    shape = reuse_text_shape(slide, reference, sample) if sample is not None else None
                    if shape is not None:
                        shape.left, shape.top, shape.width, shape.height = sample.left, sample.top, sample.width, sample.height
                    slots.append((replace(item, position=scale_bounds(item.position), color=ink), shape))
            else:
                slots = _place_template_items(slide, items, parked, scale_bounds, deck, ink, standard=standard)
            used = {shape.shape_id for _, shape in slots if shape is not None}
            for shape in list(slide.placeholders):
                if shape.shape_id not in used:
                    shape.element.getparent().remove(shape.element)
        for index, (item, placeholder) in enumerate(slots):
            size_override = (page, item.name) in font_sizes
            if size_override:
                item = replace(item, font_size=font_sizes[page, item.name])
            sample = samples[index] if template is not None and placeholder is not None else None
            _add_text(slide, item, font_name, placeholder=placeholder, standard_spacing=standard,
                      sample=sample, size_override=size_override)
        if slide_spec.chart:
            _add_chart(slide, read_series(sources, slide_spec.chart), theme, has_picture, font_name,
                       position=chart_position, palette=theme_palette(slide) if template is not None else None)
        if has_picture:
            _add_illustration(slide, slide_spec, theme, artwork, font_name, scale_bounds=scale_bounds, ink=ink)

    clear_example_slides(deck, len(examples))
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


def _typeface(properties, tag) -> str:
    family = properties.find(qn(tag)) if properties is not None else None
    return family.get("typeface", "") if family is not None else ""


def _template_ink(slide, deck):
    palette = theme_palette(slide)
    background, pixels = background_design(slide, palette)
    if pixels is None and background is None:
        for shape in slide.shapes:
            if (shape.name.startswith(ART_PREFIX) and (shape.width or 0) >= .85 * deck.slide_width
                and (shape.height or 0) >= .85 * deck.slide_height):
                layers = shape_art(shape, palette)
                if layers:
                    background, pixels = layers[0].color, layers[0].pixels
    if pixels:
        try:
            with Image.open(BytesIO(pixels)) as raster:
                background = ImageStat.Stat(raster.convert("RGB").resize((32, 32))).mean
        except (OSError, Image.DecompressionBombError):
            pass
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
        background = chart._chartSpace.xpath("./c:spPr/a:solidFill/a:srgbClr")
        if background:
            result.chart_background = tuple(bytes.fromhex(background[0].get("val")))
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
    elif is_embedded_picture(shape):
        result.kind = "picture"
        result.image_sha256 = sha256(shape.image.blob).hexdigest()
    elif shape.shape_type == MSO_SHAPE_TYPE.MEDIA:
        result.kind = "media"
    elif shape.has_text_frame:
        result.kind = "text"
        result.text = shape.text_frame.text
        runs = text_run_sizes(shape)
        if runs:
            result.font_families = sorted({
                family
                for run, _ in runs
                for family in (_typeface(run.rPr, "a:latin"), _typeface(run.rPr, "a:ea"))
            })
            first = runs[0][0].rPr
            result.font_name = _typeface(first, "a:latin") or None
            rgb = first.find(qn("a:solidFill") + "/" + qn("a:srgbClr")) if first is not None else None
            if rgb is not None and len(rgb.get("val", "")) == 6:
                result.color = tuple(bytes.fromhex(rgb.get("val")))
            result.run_font_sizes = [size for _, size in runs]
            result.font_size_pt = result.run_font_sizes[0] / 100
    return result


def inspect_deck(path: Path | BinaryIO) -> DeckSnapshot:
    deck = Presentation(path)
    snapshot = DeckSnapshot(width_emu=deck.slide_width, height_emu=deck.slide_height, slides=[])
    for slide in deck.slides:
        palette = theme_palette(slide)
        color, image = background_design(slide, palette)
        shapes = []
        art = {}
        for shape in slide.shapes:
            state = _inspect_shape(shape)
            if state.image_sha256:
                snapshot._images.setdefault(state.image_sha256, shape.image.blob)
            shapes.append(state)
            if state.name.startswith(ART_PREFIX):
                art[state.shape_id] = shape_art(shape, palette)
        page = SlideSnapshot(slide_id=slide.slide_id, shapes=shapes, background=color)
        page._background_image = image
        page._slide_art = art
        layout = slide.slide_layout
        if slide.element.get("showMasterSp", "1") not in {"0", "false"}:
            inherited = list(layout.shapes)
            if layout.element.get("showMasterSp", "1") not in {"0", "false"}:
                inherited = list(layout.slide_master.shapes) + inherited
            page._master_art = [layer for shape in inherited if not shape.is_placeholder
                                for layer in shape_art(shape, palette)]
        snapshot.slides.append(page)
    return snapshot
