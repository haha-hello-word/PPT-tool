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
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from PIL import Image

from ppt_agent import layouts
from ppt_agent.media import Illustration
from ppt_agent.template_design import (
    ART_PREFIX, apply_visuals, copy_image_links, fit_beside_artwork, is_closing_title, is_embedded_picture, is_media,
    card_regions, match_slots, overlaps_content, reuse_text_shape, sample_run, special_title_role, template_page_map,
    unused_card_panels,
)
from ppt_agent.template_preview import background_design, inherited_art_sources, run_color, shape_art, theme_palette
from ppt_agent.template_profile import authored_background, color_contrast, rgb_background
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
              sample=None, size_override=False, template_background=None, palette=None):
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
        elif template_background is not None:
            run.font.size = Pt(max(14, min(item.font_size, run.font.size.pt)))
        if placeholder is None:
            run.font.bold = item.bold
            run.font.color.rgb = RGBColor(*item.color)
        elif template_background is not None:
            preferred = run_color(run._r.rPr, palette)
            if preferred is None or color_contrast(preferred, template_background) < (3.4 if item.bold else 4.5):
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
    native_frame=None,
) -> None:
    x, y, width, height = native_frame or scale_bounds(layouts.artwork_box(spec, theme))
    picture = BytesIO(artwork.png)
    with Image.open(picture) as raster:
        image_ratio = raster.width / raster.height
        scale = min(width / raster.width, height / raster.height)
        actual_width, actual_height = round(raster.width * scale), round(raster.height * scale)
    picture.seek(0)
    if native_frame:
        shape = slide.shapes.add_picture(picture, x, y, width, height)
        ratio = width / height
        if image_ratio > ratio:
            shape.crop_left = shape.crop_right = (1 - ratio / image_ratio) / 2
        else:
            shape.crop_top = shape.crop_bottom = (1 - image_ratio / ratio) / 2
    else:
        shape = slide.shapes.add_picture(
            picture, x + (width - actual_width) // 2, y + (height - actual_height) // 2,
            width=actual_width, height=actual_height,
        )
    shape.name = "illustration"
    if artwork.credit:
        link = "查看许可" if artwork.license_url else "查看来源"
        credit = layouts.TextBox(
            "image_credit", artwork.credit + " · " + link, _artwork_credit(spec, theme, scale_bounds, native_frame), 9,
            ink or (layouts.COVER_MUTED if layouts.dark_cover(spec, theme) else theme.ink),
        )
        label = _add_text(slide, credit, font_name)
        label.text_frame.paragraphs[0].runs[0].hyperlink.address = artwork.source_url
    if artwork.source_url:
        notes = slide.notes_slide.notes_text_frame
        if notes is not None:
            notes.text = "\n".join(filter(None, (notes.text, artwork.label, artwork.credit,
                                                  artwork.source_url, artwork.license_url)))


def _artwork_credit(spec, theme, scale_bounds, native_frame):
    if not native_frame:
        return scale_bounds(layouts.credit_box(spec, theme))
    x, y, w, h = native_frame
    _, gap, _, height = scale_bounds(layouts.box(0, .08, 0, .43))
    return x, y + h + gap, w, height


def build_deck(
    spec: DeckSpec, sources: SourceIndex, output: Path, *,
    images: dict[int, Illustration] | None = None, font_name: str | None = layouts.FONT_NAME,
    template: bytes | None = None, standard_pages: set[int] | None = None,
    font_sizes: dict[tuple[int, str], int] | None = None, presentation_examples=(), style_accent=None, template_pages=None,
    outline_roles=None,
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
    sample_roles = template_pages if template_pages is not None else template_page_map(examples, deck)

    def scale_bounds(bounds):
        return tuple(
            round(value * scale)
            for value, scale in zip(bounds, (deck.slide_width / layouts.WIDTH, deck.slide_height / layouts.HEIGHT) * 2)
        )
    theme = THEMES[spec.theme]
    images = images or {}
    font_sizes = font_sizes or {}
    standard_pages = standard_pages or set()
    outline_roles = outline_roles or {}
    for page, slide_spec in enumerate(spec.slides, 1):
        artwork = images.get(page)
        source_urls = []
        extracts = []
        for reference in slide_spec.evidence:
            excerpt = resolve_evidence(sources, reference)
            if url := sources[reference.material_id].source_url:
                source_urls.append(url)
            elif template is not None and len(extracts) < 4:
                extracts.append(f"{sources[reference.material_id].path.name} · 第 {reference.first_line}–{reference.last_line} 行\n{excerpt[:350]}")
        if slide_spec.chart and (chart_source := sources.get(slide_spec.chart.material_id)) and chart_source.source_url:
            source_urls.append(chart_source.source_url)
        has_picture = artwork is not None
        role = slide_spec.layout
        special = outline_roles.get(page) or special_title_role(slide_spec.title)
        if special in sample_roles and not slide_spec.chart:
            role = special
        if role in {"cover", "bullets"} and page == len(spec.slides) and is_closing_title(slide_spec.title):
            role = "closing"
        candidates = sample_roles.get("picture" if has_picture and role == "bullets" else role, ())
        reference = examples[candidates[max(0, page - 2) % len(candidates)] - 1] if candidates else None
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
        if extracts:
            notes.append("演讲参考材料\n" + "\n\n".join(dict.fromkeys(extracts)))
        if notes and (frame := slide.notes_slide.notes_text_frame) is not None:
            frame.text = "\n\n".join(notes)
        standard = page in standard_pages
        items = [item for item in layouts.text_boxes(slide_spec, theme, has_picture) if item.text]
        chart_position = scale_bounds(layouts.chart_box(theme, has_picture))
        native_frame = None
        if template is None:
            slide.background.fill.solid()
            cover = layouts.dark_cover(slide_spec, theme)
            slide.background.fill.fore_color.rgb = RGBColor(*(theme.cover_ink if cover else theme.background))
            ink = None
            slots = [(item, None) for item in items]
            background, palette, samples = None, None, []
            backplates = []
        else:
            boxes = [scale_bounds(item.position) for item in items]
            if slide_spec.chart and not has_picture and not standard:
                chart_position = _authored_asset_frame(reference, deck, boxes, chart=True) or _native_chart_position(slide, deck) or chart_position
            parked = [chart_position] if slide_spec.chart else []
            if has_picture:
                native_frame = _authored_asset_frame(reference, deck, boxes + parked) if not standard else None
                parked += [native_frame or scale_bounds(layouts.artwork_box(slide_spec, theme)),
                           _artwork_credit(slide_spec, theme, scale_bounds, native_frame)]
            reserved = []
            if not has_picture and not slide_spec.chart:
                boxes, reserved = fit_beside_artwork(reference, deck, boxes)
            samples = (match_slots(reference, deck, items, boxes, parked + reserved, role=role)
                       if reference is not None and not standard else [None] * len(items))
            rows = []
            if reference is not None and not standard and len(items) >= 2:
                title_region, = match_slots(reference, deck, items[:1], boxes[:1], parked + reserved, role=role)
                rows = card_regions(reference, deck, role, slide_spec.body + slide_spec.right_body,
                                    title_region, parked + reserved + ([] if title_region else boxes[:1]))
                if rows:
                    samples = [title_region, *(region for region, _, _ in rows)]
                    boxes = boxes[:1] + [region.bounds for region, _, _ in rows]
                    items = [items[0], *(replace(items[1], name=name, text=text, bold=name.startswith("card_heading"))
                                        for _, text, name in rows)]
            protected = parked + [
                sample.bounds if sample is not None else bounds
                for sample, bounds in zip(samples, boxes, strict=True)
            ]
            apply_visuals(reference, slide, [region for region in samples if region is not None],
                          protected=protected, canvas=(deck.slide_width, deck.slide_height),
                          omit_panels=unused_card_panels(reference, deck, role, rows))
            palette = theme_palette(slide)
            background = _template_background(slide, deck, palette)
            backplates = [layer for shape in slide.shapes if shape.name.startswith(ART_PREFIX)
                          for layer in shape_art(shape, palette)]
            ink = _readable_ink(background, palette.get("tx1"))
            accent = _readable_ink(background, style_accent or palette.get("accent1"))
            if any(sample is not None for sample in samples) or reserved:
                slots = []
                for item, sample, bounds in zip(items, samples, boxes, strict=True):
                    shape = reuse_text_shape(slide, reference, sample.shape) if sample is not None else None
                    if shape is not None:
                        shape.left, shape.top, shape.width, shape.height = sample.bounds
                    slots.append((replace(item, position=bounds, color=accent if item.name == "title" else ink), shape))
            else:
                slots = _place_template_items(slide, items, parked, scale_bounds, deck, ink, accent, standard=standard)
            used = {shape.shape_id for _, shape in slots if shape is not None}
            for shape in list(slide.placeholders):
                if shape.shape_id not in used:
                    shape.element.getparent().remove(shape.element)
        for index, (item, placeholder) in enumerate(slots):
            size_override = (page, item.name) in font_sizes
            if size_override:
                item = replace(item, font_size=font_sizes[page, item.name])
            sample = samples[index] if template is not None and placeholder is not None else None
            bounds = (placeholder.left, placeholder.top, placeholder.width, placeholder.height) if placeholder else item.position
            surface = _region_background(bounds, backplates, background)
            if surface is not None:
                item = replace(item, color=_readable_ink(surface, item.color))
            _add_text(slide, item, font_name, placeholder=placeholder, standard_spacing=standard,
                      sample=sample.shape if sample is not None else None, size_override=size_override,
                      template_background=surface, palette=palette)
        if slide_spec.chart:
            _add_chart(slide, read_series(sources, slide_spec.chart), theme, has_picture, font_name,
                       position=chart_position,
                       palette=(palette | {"accent1": style_accent or palette.get("accent1")}) if palette is not None else None)
        if has_picture:
            _add_illustration(slide, slide_spec, theme, artwork, font_name, scale_bounds=scale_bounds, ink=ink,
                              native_frame=native_frame)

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


def _template_background(slide, deck, palette):
    color = authored_background(slide, deck, palette)
    if color is not None:
        return color
    accent = palette.get("accent1") or (79, 129, 189)
    color = tuple(round(channel * .12 + 255 * .88) for channel in accent)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(*color)
    return color


def _readable_ink(background, preferred):
    if preferred is not None and color_contrast(preferred, background) >= 4.5:
        return preferred
    return max((layouts.COVER_TEXT, (23, 40, 64)), key=lambda color: color_contrast(color, background))


def _region_background(bounds, layers, default):
    x, y, w, h = bounds
    for layer in reversed(layers):
        a, b, width, height = layer.bounds
        if (not layer.ellipse and a <= x and b <= y and x + w <= a + width and y + h <= b + height
            and (surface := rgb_background(layer.color, layer.pixels)) is not None):
            return surface
    return default


def _native_chart_position(slide, deck):
    for shape in slide.placeholders:
        if shape.placeholder_format.type == PP_PLACEHOLDER.CHART:
            x, y, width, height = shape.left, shape.top, shape.width, shape.height
            if (0 <= x and 0 <= y and width > 0 and height > 0 and
                x + width <= deck.slide_width and y + height <= deck.slide_height):
                return x, y, width, height
    return None


def _authored_asset_frame(reference, deck, protected, *, chart=False):
    if reference is None:
        return None
    frames = []
    for shape in reference.shapes:
        kind = shape.placeholder_format.type if shape.is_placeholder else None
        if chart and not (shape.has_chart or kind == PP_PLACEHOLDER.CHART):
            continue
        if not chart and not (kind == PP_PLACEHOLDER.PICTURE or is_embedded_picture(shape)):
            continue
        box = shape.left, shape.top, shape.width, shape.height
        if None in box:
            continue
        x, y, w, h = box
        canvas = deck.slide_width, deck.slide_height
        if (x >= 0 and y >= 0 and x + w <= canvas[0] and y + h <= canvas[1] * (1 if chart else .88)
            and .12 <= w * h / (canvas[0] * canvas[1]) <= .65 and not overlaps_content(box, protected, canvas)):
            frames.append(box)
    return max(frames, key=lambda box: box[2] * box[3], default=None)


def _place_template_items(slide, items, parked, scale, deck, ink, accent, *, standard=False):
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
        fallback = replace(item, position=chosen[index], color=accent if item.name == "title" else ink)
        if shape is not None:
            bounds = shape.left, shape.top, shape.width, shape.height
            left, top, width, height = bounds
            others = parked + chosen[:index] + chosen[index + 1:]
            if (not standard and 0 <= left and 0 <= top and width > 0 and height > 0 and left + width <= deck.slide_width
                and top + height <= deck.slide_height and not any(intersects(bounds, other) for other in others)):
                chosen[index] = bounds
                placements.append((fallback, shape))
                continue
            # The placeholder style can still be used at the fallback geometry.
            shape.left, shape.top, shape.width, shape.height = chosen[index]
        placements.append((fallback, shape))
    return placements


def _inspect_shape(shape, palette=None) -> ShapeSnapshot:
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
            result.color = run_color(first, palette or {})
            result.run_font_sizes = [size for _, size in runs]
            result.font_size_pt = result.run_font_sizes[0] / 100
    return result


def inspect_deck(path: Path | BinaryIO, *, page_limit: int | None = None) -> DeckSnapshot:
    return _deck_snapshot(Presentation(path), page_limit=page_limit)


def inspect_template_cover(raw: bytes) -> DeckSnapshot:
    deck = open_template(raw)
    if not deck.slides:
        deck.slides.add_slide(select_layout(deck, "cover", False))
    return _deck_snapshot(deck, page_limit=1, include_template_art=True)


def _deck_snapshot(deck, *, page_limit: int | None = None, include_template_art=False) -> DeckSnapshot:
    snapshot = DeckSnapshot(width_emu=deck.slide_width, height_emu=deck.slide_height, slides=[])
    for index, slide in enumerate(deck.slides):
        if page_limit is not None and index >= page_limit:
            break
        palette = theme_palette(slide)
        color, image = background_design(slide, palette)
        shapes = []
        art = {}
        for shape in slide.shapes:
            state = _inspect_shape(shape, palette)
            if state.image_sha256:
                snapshot._images.setdefault(state.image_sha256, shape.image.blob)
            shapes.append(state)
            has_crop = state.image_sha256 and any((shape.crop_left, shape.crop_top, shape.crop_right, shape.crop_bottom))
            if state.name.startswith(ART_PREFIX) or is_media(shape.element) or has_crop or (include_template_art and not state.text):
                if layers := shape_art(shape, palette):
                    art[state.shape_id] = layers
        page = SlideSnapshot(slide_id=slide.slide_id, shapes=shapes, background=color)
        page._background_image = image
        page._slide_art = art
        page._master_art = [layer for shape in inherited_art_sources(slide) for layer in shape_art(shape, palette)]
        snapshot.slides.append(page)
    return snapshot
