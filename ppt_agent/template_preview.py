"""Extract common PowerPoint decorations for the approximate workbench preview."""

from dataclasses import dataclass
from functools import lru_cache

from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn

from ppt_agent.template_design import group_transform, is_media, transformed_bounds


@dataclass(frozen=True)
class ArtLayer:
    bounds: tuple[int, int, int, int]
    pixels: bytes | None = None
    color: tuple[int, int, int] | None = None
    ellipse: bool = False
    crop: tuple[float, float, float, float] = (0, 0, 0, 0)


def _rgb(element, palette):
    if element is None:
        return None
    color = next(element.iter(qn("a:srgbClr"), qn("a:sysClr"), qn("a:schemeClr")), None)
    if color is not None:
        if color.tag == qn("a:schemeClr"):
            result = palette.get(color.get("val"))
        else:
            value = color.get("lastClr", "") if color.tag == qn("a:sysClr") else color.get("val", "")
            try:
                result = tuple(bytes.fromhex(value)) if len(value) == 6 else None
            except ValueError:
                result = None
        if result is not None:
            for child in color:
                raw = child.get("val", "")
                if not raw.isdecimal():
                    continue
                factor = int(raw) / 100000
                if child.tag == qn("a:lumMod") or child.tag == qn("a:shade"):
                    result = tuple(round(value * factor) for value in result)
                elif child.tag == qn("a:lumOff"):
                    result = tuple(round(value + 255 * factor) for value in result)
                elif child.tag == qn("a:tint"):
                    result = tuple(round(value * factor + 255 * (1 - factor)) for value in result)
            return tuple(max(0, min(255, value)) for value in result)
    return None


def run_color(properties, palette):
    if properties is not None:
        for tag in ("a:solidFill", "a:pattFill", "a:gradFill"):
            color = _rgb(properties.find(qn(tag)), palette)
            if color is not None:
                return color
    return None


@lru_cache(maxsize=16)
def _theme_colors(raw):
    root = parse_xml(raw)
    scheme = root.find(".//" + qn("a:clrScheme"))
    return {node.tag.rsplit("}", 1)[-1]: _rgb(node, {}) for node in scheme} if scheme is not None else {}


def theme_palette(slide):
    layout = slide.slide_layout
    master = layout.slide_master
    try:
        theme = master.part.part_related_by(RT.THEME)
    except KeyError:
        return {}
    colors = _theme_colors(theme.blob)
    mapping = {}
    for owner, path in ((master, "./p:clrMap"), (layout, "./p:clrMapOvr/a:overrideClrMapping"),
                        (slide, "./p:clrMapOvr/a:overrideClrMapping")):
        for node in owner.element.xpath(path):
            mapping.update(node.attrib)
    return colors | {alias: colors.get(key) for alias, key in mapping.items()}


def _embedded(element, part):
    # Use only packaged images; previews never follow external template links.
    for blip in element.iter(qn("a:blip")):
        rel = part.rels.get(blip.get(qn("r:embed"), ""))
        if rel is not None and rel.reltype == RT.IMAGE and not rel.is_external:
            return rel.target_part.blob
    return None


def background_design(slide, palette):
    layout = slide.slide_layout
    for owner in (slide, layout, layout.slide_master):
        background = owner.element.xpath("./p:cSld/p:bg")
        if background:
            return _rgb(background[0], palette), _embedded(background[0], owner.part)
    return None, None


def inherited_art_sources(slide):
    layout = slide.slide_layout
    if slide.element.get("showMasterSp", "1").lower() in {"0", "false"}:
        return []
    owners = [layout.slide_master, layout] if layout.element.get("showMasterSp", "1").lower() not in {"0", "false"} else [layout]
    return [shape for owner in owners for shape in owner.shapes if not shape.is_placeholder]


def shape_art(shape, palette, transform=(0, 0, 1, 1)):
    x, y, width, height = shape.left, shape.top, shape.width, shape.height
    if None in (x, y, width, height) or width <= 0 or height <= 0:
        return []
    bounds = transformed_bounds(shape, transform)
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        child_transform = group_transform(shape, transform)
        return [layer for child in shape.shapes for layer in shape_art(child, palette, child_transform)] if child_transform else []
    if shape.shape_type == MSO_SHAPE_TYPE.MEDIA or is_media(shape.element):
        poster = _embedded(shape.element, shape.part)
        return [ArtLayer(bounds, pixels=poster)] if poster else []
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        pixels = _embedded(shape.element, shape.part)
        crop = (shape.crop_left, shape.crop_top, shape.crop_right, shape.crop_bottom)
        return [ArtLayer(bounds, pixels=pixels, crop=crop)] if pixels else []
    for props in shape.element.xpath("./p:spPr"):
        for fill in props.xpath("./a:solidFill | ./a:gradFill | ./a:blipFill"):
            pixels, color = _embedded(fill, shape.part), _rgb(fill, palette)
            ellipse = shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and shape.auto_shape_type == MSO_AUTO_SHAPE_TYPE.OVAL
            if pixels or color:
                return [ArtLayer(bounds, pixels, color, ellipse)]
        if not props.xpath("./a:noFill"):
            for fill in shape.element.xpath("./p:style/a:fillRef[@idx!='0']"):
                color = _rgb(fill, palette)
                if color:
                    return [ArtLayer(bounds, color=color)]
    return []
