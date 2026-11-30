"""Apply compatible template backgrounds and decoration to an existing editable deck."""

from io import BytesIO

from PIL import Image, ImageStat
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

from ppt_agent.pptx_io import _pending_output
from ppt_agent.template_design import append_artwork, reference_slide
from ppt_agent.template_preview import background_design, theme_palette
from ppt_agent.templates import open_template


def _brightness(color, pixels):
    if pixels:
        try:
            with Image.open(BytesIO(pixels)) as image:
                return ImageStat.Stat(image.convert("L").resize((32, 32))).mean[0]
        except (OSError, ValueError, Image.DecompressionBombError):
            return None
    return sum(color) / 3 if color else 255


def _set_background(slide, color, pixels):
    if not pixels:
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor(*color)
        return True
    try:
        _, rel = slide.part.get_or_add_image_part(BytesIO(pixels))
    except (OSError, ValueError):
        return False
    background = OxmlElement("p:bg")
    properties = OxmlElement("p:bgPr")
    fill = OxmlElement("a:blipFill")
    raster = OxmlElement("a:blip")
    raster.set(qn("r:embed"), rel)
    stretch = OxmlElement("a:stretch")
    stretch.append(OxmlElement("a:fillRect"))
    fill.extend((raster, stretch))
    properties.extend((fill, OxmlElement("a:effectLst")))
    background.append(properties)
    old = slide.element.cSld.find(qn("p:bg"))
    if old is None:
        slide.element.cSld.insert(0, background)
    else:
        slide.element.cSld.replace(old, background)
    return True


def restyle_deck(source, template, output):
    deck = Presentation(source)
    style = open_template(template)
    examples = list(style.slides)
    if not examples:
        layout = next(layout for master in style.slide_masters for layout in master.slide_layouts)
        examples = [style.slides.add_slide(layout)]
    canvas = deck.slide_width, deck.slide_height
    scale = canvas[0] / style.slide_width, canvas[1] / style.slide_height
    updated, skipped = 0, 0

    for page, slide in enumerate(deck.slides, 1):
        role = "cover" if page == 1 else ("column_chart" if any(shape.has_chart for shape in slide.shapes) else "bullets")
        reference = reference_slide(examples, style, page, role)
        original = background_design(slide, theme_palette(slide))
        color, pixels = background_design(reference, theme_palette(reference))
        old_brightness, new_brightness = _brightness(*original), _brightness(color, pixels)
        needs_contrast = any(shape.has_text_frame and shape.text.strip() or shape.has_chart or shape.has_table
                             for shape in slide.shapes)
        similar = old_brightness is not None and new_brightness is not None and (
            abs(old_brightness - new_brightness) <= 85 or (min(old_brightness, new_brightness) >= 170)
        )
        background_changed = False
        if (color or pixels) and original != (color, pixels):
            if similar or not needs_contrast:
                background_changed = _set_background(slide, color, pixels)
            else:
                skipped += 1
        rectangles = ((shape.left, shape.top, shape.width, shape.height) for shape in slide.shapes)
        reserved = [bounds for bounds in rectangles if None not in bounds and bounds[2] > 0 and bounds[3] > 0]
        owners = [reference]
        if reference.element.get("showMasterSp", "1") not in ("0", "false"):
            layout = reference.slide_layout
            owners.append(layout)
            if layout.element.get("showMasterSp", "1") not in ("0", "false"):
                owners.append(layout.slide_master)
        additions = sum(append_artwork(
            owner, slide, protected=reserved, canvas=canvas, scale=scale, behind=True,
        ) for owner in owners)
        if additions or background_changed:
            updated += 1

    if not updated:
        raise ValueError("没有找到适合当前文稿的背景或装饰。请换一个模板。")
    with _pending_output(output) as intermediate:
        deck.save(intermediate)
    return updated, skipped
