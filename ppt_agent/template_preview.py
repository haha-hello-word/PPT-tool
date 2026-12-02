"""Extract common PowerPoint decorations for the approximate workbench preview."""

from dataclasses import dataclass
from functools import lru_cache

from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn


@dataclass(frozen=True)
class ArtLayer:
    bounds: tuple[int, int, int, int]
    pixels: bytes | None = None
    color: tuple[int, int, int] | None = None
    ellipse: bool = False
    crop: tuple[float, float, float, float] = (0, 0, 0, 0)


def _rgb(element, palette):
    color = next(element.iter(qn("a:srgbClr"), qn("a:sysClr"), qn("a:schemeClr")), None)
    if color is not None:
        if color.tag == qn("a:schemeClr"):
            return palette.get(color.get("val"))
        value = color.get("lastClr", "") if color.tag == qn("a:sysClr") else color.get("val", "")
        if len(value) == 6:
            try:
                return tuple(bytes.fromhex(value))
            except ValueError:
                pass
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
        if rel is not None and not rel.is_external:
            return rel.target_part.blob
    return None


def background_design(slide, palette):
    layout = slide.slide_layout
    for owner in (slide, layout, layout.slide_master):
        background = owner.element.xpath("./p:cSld/p:bg")
        if background:
            return _rgb(background[0], palette), _embedded(background[0], owner.part)
    return None, None


def shape_art(shape, palette, transform=(0, 0, 1, 1)):
    x, y, width, height = shape.left, shape.top, shape.width, shape.height
    if None in (x, y, width, height) or width <= 0 or height <= 0:
        return []
    dx, dy, sx, sy = transform
    bounds = round(dx + x * sx), round(dy + y * sy), round(width * sx), round(height * sy)
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        xfrm = shape.element.grpSpPr.xfrm
        if xfrm is None or xfrm.chOff is None or xfrm.chExt is None or not (xfrm.chExt.cx and xfrm.chExt.cy):
            return []
        sub_x, sub_y = sx * width / xfrm.chExt.cx, sy * height / xfrm.chExt.cy
        sub_transform = (bounds[0] - xfrm.chOff.x * sub_x, bounds[1] - xfrm.chOff.y * sub_y, sub_x, sub_y)
        return [layer for child in shape.shapes for layer in shape_art(child, palette, sub_transform)]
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
