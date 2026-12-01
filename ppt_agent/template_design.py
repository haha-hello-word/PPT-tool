"""Reuse the visual parts of a reference slide while replacing sample content."""

from copy import deepcopy
from dataclasses import dataclass, replace
from functools import lru_cache
from io import BytesIO
from itertools import product
import re

from PIL import Image
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement

ART_PREFIX = "模板装饰 · "
GRAPHICS = {qn(f"p:{name}") for name in ("sp", "pic", "grpSp", "cxnSp")}
RELATIONSHIP_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PAGE_ROLES = ("cover", "bullets", "two_columns", "column_chart", "picture", "closing")
SPECIAL_ROLES = ("agenda", "divider", "summary", "risk")
NUMBER = re.compile(r"\s*\d{1,2}\s*")
BODY_PROMPT = re.compile(r"(?:输入|填写|添加).{0,8}(?:正文|内容)|(?:add|enter|insert)\s+(?:body|text)", re.I)


@dataclass(frozen=True)
class TextRegion:
    shape: object
    bounds: tuple[int, int, int, int]
    root_id: int

    @property
    def text(self):
        return self.shape.text.strip()


def transformed_bounds(shape, transform):
    dx, dy, sx, sy = transform
    x, y, w, h = _bounds(shape)
    return round(dx + x * sx), round(dy + y * sy), round(w * sx), round(h * sy)


def group_transform(shape, transform):
    xfrm = shape.element.grpSpPr.xfrm
    if xfrm is None or xfrm.chOff is None or xfrm.chExt is None or not (xfrm.chExt.cx and xfrm.chExt.cy):
        return None
    x, y, w, h = transformed_bounds(shape, transform)
    sx, sy = w / xfrm.chExt.cx, h / xfrm.chExt.cy
    return x - xfrm.chOff.x * sx, y - xfrm.chOff.y * sy, sx, sy


def _walk_regions(shapes, transform=(0, 0, 1, 1), root_id=None):
    for shape in shapes:
        if not _has_area(shape):
            continue
        owner = shape.shape_id if root_id is None else root_id
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            if not shape.rotation and (child := group_transform(shape, transform)):
                yield from _walk_regions(shape.shapes, child, owner)
        elif shape.has_text_frame and shape.text.strip() and not shape.rotation:
            yield TextRegion(shape, transformed_bounds(shape, transform), owner)


def is_media(element):
    if element.tag != qn("p:pic"):
        return False
    properties = element.find(f"{qn('p:nvPicPr')}/{qn('p:nvPr')}")
    return properties is not None and any(
        node.tag.rsplit("}", 1)[-1] in {"videoFile", "audioFile", "wavAudioFile", "quickTimeFile", "media"}
        for node in properties.iter()
    )


def _bounds(shape):
    return shape.left, shape.top, shape.width, shape.height


def _has_area(shape):
    return all(value is not None for value in _bounds(shape)) and shape.width > 0 and shape.height > 0


def is_embedded_picture(shape):
    if shape.shape_type != MSO_SHAPE_TYPE.PICTURE or is_media(shape.element):
        return False
    blip = next(shape.element.iter(qn("a:blip")), None)
    if blip is None:
        return False
    relation = shape.part.rels.get(blip.get(qn("r:embed"), ""))
    return relation is not None and relation.reltype == RT.IMAGE and not relation.is_external


def overlaps_content(bounds, protected, canvas):
    x, y, width, height = bounds
    if min(width, height) <= 0 or width * height >= .65 * canvas[0] * canvas[1]:
        return False
    for left, top, other_width, other_height in protected:
        overlap_width = max(0, min(x + width, left + other_width) - max(x, left))
        overlap_height = max(0, min(y + height, top + other_height) - max(y, top))
        if overlap_width * overlap_height > .1 * min(width * height, other_width * other_height):
            return True
    return False


def text_regions(slide, deck):
    return [
        region for region in _walk_regions(slide.shapes)
        if region.bounds[2] >= deck.slide_width * .085 and region.bounds[3] >= deck.slide_height * .031
        and (region.bounds[0] >= 0 and region.bounds[1] >= 0
             and region.bounds[0] + region.bounds[2] <= deck.slide_width * 1.002
             and region.bounds[1] + region.bounds[3] <= deck.slide_height * 1.002)
    ]


def is_closing_title(heading):
    return bool(re.search(r"总结|结语|结论|小结|回顾|^致谢|谢谢|感谢|^答疑|^问答|^结尾|^结束|^封底|^尾页|^q\s*&\s*a|^thank|^conclusion|^summary|^recap|^closing", heading, re.I))


def special_title_role(title):
    for role, pattern in (("agenda", r"^\s*(?:目录|议程|agenda\b|contents?\b|contants?\b)"),
                          ("summary", r"^(?:项目摘要|执行摘要|内容摘要|一页纸摘要|项目概览|executive summary)"),
                          ("risk", r"^(?:风险|risk\b)")):
        if re.search(pattern, title, re.I):
            return role
    return None


def preferred_title(slide, slots, role):
    if role in SPECIAL_ROLES:
        label = next((r for r in slots if special_title_role(r.text) == role), None)
        if label:
            return label
    native = slide.shapes.title
    if native is not None:
        found = next((r for r in slots if r.shape.shape_id == native.shape_id), None)
        if found:
            return found
    readable = [r for r in slots if not NUMBER.fullmatch(r.text) and not BODY_PROMPT.search(r.text)] or slots
    if role in {"cover", "closing", "divider"}:
        return max(readable, key=lambda r: r.bounds[2] * r.bounds[3] / max(8, len(r.text)) ** .25, default=None)
    return min(readable, key=lambda r: (r.bounds[1], -r.bounds[2]), default=None)


def _profile(slide, deck):
    slots = text_regions(slide, deck)
    title = preferred_title(slide, slots, "bullets")
    heading = title.text.split("\n", 1)[0].strip() if title is not None else ""
    bodies = [region.bounds for region in slots if region is not title]
    columns = any(
        (a[0] + a[2] <= b[0] or b[0] + b[2] <= a[0])
        and min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1]) >= .2 * min(a[3], b[3])
        for index, a in enumerate(bodies) for b in bodies[index + 1:]
    )
    chart = any(shape.has_chart or shape.has_table for shape in slide.shapes)
    picture = any(is_embedded_picture(shape) and _has_area(shape)
                  and .10 <= shape.width * shape.height / (deck.slide_width * deck.slide_height) <= .75
                  for shape in slide.shapes)
    kind = slide.slide_layout.name.strip().casefold()
    cover = bool(re.search(r"封面|题名|^cover\b", kind) or re.search(r"^封面|^cover\b", heading, re.I)
                 or (re.search(r"标题幻灯片|^title slide$", kind) and len(slots) <= 3))
    closing = any(is_closing_title(r.text.split("\n", 1)[0]) for r in slots if len(r.text) <= 32)
    special = special_title_role(heading)
    if (special != "agenda" and not cover and not closing and not chart and len(slots) == 2
        and any(NUMBER.fullmatch(r.text) for r in slots)):
        special = "divider"
    if not special and len(slots) >= 8 and columns and heading.strip() in {"项目介绍", "项目概况", "概览"}:
        special = "summary"
    return slots, cover, closing, chart, columns, picture, special


def slide_role(slide, deck, page):
    slots, cover, closing, chart, columns, picture, special = _profile(slide, deck)
    if chart:
        return "column_chart"
    if closing:
        return "closing"
    if special:
        return special
    if columns:
        return "two_columns"
    if cover or (page == 1 and sum(len(shape.text.strip()) for shape in slots) < 150):
        return "cover"
    return "picture" if picture else "bullets"


def _rank_pages(profiles, role, has_picture=False):
    usable = [pair for pair in profiles if pair[1][0]] or profiles
    ranking = []
    for index, (number, traits) in enumerate(usable):
        slots, cover, closing, chart, columns, picture, special = traits
        if role in SPECIAL_ROLES:
            if special == role:
                ranking.append((min(len(slots), 8), number))
            continue
        if role == "cover":
            fit = 12 * cover + 5 * (index == 0) - 7 * chart - 4 * closing - 3 * columns
        elif role == "column_chart":
            fit = 12 * chart - 5 * cover - 5 * closing - 2 * (index == 0 and not chart and len(usable) > 1)
        elif role == "two_columns":
            fit = 12 * columns - 8 * chart - 5 * cover - 5 * closing
        elif role == "closing":
            fit = 12 * closing + 4 * (index == len(usable) - 1) + 2 * picture - cover - 8 * chart
        else:
            fit = 4 * picture + 3 * (picture and (has_picture or role == "picture")) - 8 * chart - 6 * closing - 4 * cover - 2 * columns
            if index == 0 and len(usable) > 1:
                fit -= 2
            fit += 2 * (len(slots) > 1)
        penalty = 10 if special in {"agenda", "divider"} else 0
        ranking.append((fit + min(len(slots), 2) - penalty, number))
    ranking.sort(key=lambda item: (-item[0], item[1]))
    return tuple(number for score, number in ranking if score == ranking[0][0])


def template_page_map(examples, deck):
    profiles = [(number, _profile(slide, deck)) for number, slide in enumerate(examples, 1)]
    return {role: ranked for role in (*PAGE_ROLES, *SPECIAL_ROLES) if (ranked := _rank_pages(profiles, role))} if profiles else {}


def reference_slide(examples, deck, page, role, *, has_picture=False):
    if not examples:
        return None
    ranked = _rank_pages([(i, _profile(slide, deck)) for i, slide in enumerate(examples, 1)], role, has_picture)
    return examples[ranked[(page - 1) % len(ranked)] - 1] if ranked else reference_slide(examples, deck, page, "bullets")


@lru_cache(maxsize=48)
def _image_alpha_box(raw):
    try:
        with Image.open(BytesIO(raw)) as image:
            if "A" not in image.getbands() and "transparency" not in image.info:
                return None
            image.thumbnail((256, 256))
            alpha = image.convert("RGBA").getchannel("A")
            bounds = alpha.point(lambda opacity: 255 if opacity > 54 else 0).getbbox()
            if bounds:
                width, height = alpha.size
                return tuple(value / dim for value, dim in zip(bounds, (width, height) * 2))
    except (OSError, ValueError, Image.DecompressionBombError):
        pass
    return None


def artwork_bounds(shape):
    left, top, width, height = _bounds(shape)
    if not is_embedded_picture(shape):
        return left, top, width, height
    try:
        if any((shape.crop_left, shape.crop_top, shape.crop_right, shape.crop_bottom)):
            return left, top, width, height
        bounds = _image_alpha_box(shape.image.blob)
    except (ValueError, KeyError, OSError, AttributeError):
        return left, top, width, height
    if bounds:
        x, y, right, bottom = bounds
        return (round(left + x * width), round(top + y * height),
                round((right - x) * width), round((bottom - y) * height))
    return left, top, width, height


def fit_beside_artwork(reference, deck, boxes):
    """Reserve an authored side illustration when constructing fallback rectangles."""
    if reference is None or not boxes:
        return boxes, []
    width, height = deck.slide_width, deck.slide_height
    photos = [artwork_bounds(shape) for shape in reference.shapes if is_embedded_picture(shape) and _has_area(shape)]
    for x, y, w, h in sorted(photos, key=lambda area: area[2] * area[3], reverse=True):
        if not .08 <= w * h / (width * height) <= .58:
            continue
        if x >= width * .43:
            left, right = width * .055, x - width * .025
        elif x + w <= width * .57:
            left, right = x + w + width * .025, width * .945
        else:
            continue
        start = min(box[0] for box in boxes)
        stop = max(box[0] + box[2] for box in boxes)
        ratio = min(1, (right - left) / (stop - start))
        placed = [(round(left + (a - start) * ratio), b, round(c * ratio), d) for a, b, c, d in boxes]
        return placed, [(x, y, w, h)]
    return boxes, []


def _region_order(region):
    x, y, _, height = region.bounds
    return round(y / max(1, height * .45)) * height * .45, x


def card_regions(reference, deck, role, points, title, protected):
    """Map points to the template's original card text and optional headings."""
    if not points:
        return []
    available = [
        region for region in text_regions(reference, deck)
        if (title is None or region.shape.shape_id != title.shape.shape_id)
        and not overlaps_content(region.bounds, protected + ([title.bounds] if title else []),
                                 (deck.slide_width, deck.slide_height))
    ]
    if role == "divider":
        badge = next((r for r in available if NUMBER.fullmatch(r.text)), None)
        return [(badge, points[0], "section_number")] if badge else []
    if role == "agenda":
        groups = {}
        for region in available:
            if region.root_id != region.shape.shape_id:
                groups.setdefault(region.root_id, []).append(region)
        cards = [next((r for r in regions if re.search(r"[\u3400-\u9fff]", r.text)), None)
                 or next((r for r in regions if not NUMBER.fullmatch(r.text)), None)
                 for regions in groups.values()]
        rows = sorted((r for r in cards if r is not None), key=_region_order)
        if len(rows) < len(points):
            rows = sorted([r for r in available if not NUMBER.fullmatch(r.text) and r.root_id == r.shape.shape_id],
                          key=_region_order)
        if len(rows) < len(points):
            return []
        output = []
        for i, (row, point) in enumerate(zip(rows, points), 1):
            output.append((row, point, f"body_{i}"))
            number = next((r for r in groups.get(row.root_id, ()) if r != row and NUMBER.fullmatch(r.text)), None)
            if number:
                output.append((number, f"{i:02d}", f"agenda_number_{i}"))
        return output
    if len(points) < 2 or role not in {"bullets", "two_columns", "summary", "risk"}:
        return []
    groups = {}
    for region in available:
        if len(region.text) >= 12 and not NUMBER.fullmatch(region.text):
            groups.setdefault(" ".join(region.text.split()), []).append(region)
    rows = max(groups.values(), key=lambda group: (len(group), sum(r.bounds[3] for r in group)), default=[])
    if len(rows) < len(points):
        return []
    rows = sorted(rows, key=_region_order)
    if any(overlaps_content(row.bounds, [other.bounds for other in rows[index + 1:]],
                            (deck.slide_width, deck.slide_height)) for index, row in enumerate(rows)):
        return []
    output = []
    body_ids = {region.shape.shape_id for region in rows}
    for i, (row, point) in enumerate(zip(rows, points), 1):
        title_match = re.fullmatch(r"([^：:\n]{2,20})[：:]\s*(\S.*)", point, re.S)
        if title_match:
            x, y, w, _ = row.bounds
            above = next((r for r in available if r.shape.shape_id not in body_ids and len(r.text) <= 22
                          and not NUMBER.fullmatch(r.text)
                          and -deck.slide_height * .01 <= y - (r.bounds[1] + r.bounds[3]) <= deck.slide_height * .065
                          and y - r.bounds[1] >= deck.slide_height * .025
                          and abs(r.bounds[0] - x) <= w * .20), None)
            if above:
                a, b, c, d = above.bounds
                above = replace(above, bounds=(a, b, c, min(d, y - b)))
                output.append((above, title_match[1], f"card_heading_{i}"))
                point = title_match[2]
        output.append((row, point, f"body_{i}"))
    return output


def _contains(outer, inner):
    x, y, w, h = outer
    a, b, width, height = inner
    return x <= a and y <= b and a + width <= x + w and b + height <= y + h


def unused_card_panels(reference, deck, role, rows):
    """Suppress only empty cards whose original text and panel can be matched."""
    if not rows:
        return []
    regions = text_regions(reference, deck)
    used = [region for region, _, name in rows if name.startswith("body_")]
    used_ids = {region.shape.shape_id for region in used}
    if role == "agenda":
        used_roots = {region.root_id for region in used if region.root_id != region.shape.shape_id}
        if not used_roots:
            return []
        other_cards = {region.root_id for region in regions if region.root_id != region.shape.shape_id
                       and NUMBER.fullmatch(region.text) and region.root_id not in used_roots}
        return [_bounds(shape) for shape in reference.shapes if shape.shape_id in other_cards]
    if role not in {"summary", "risk"}:
        return []
    prompts = {region.text for region in used if BODY_PROMPT.search(region.text)}
    canvas = deck.slide_width, deck.slide_height
    panels = [_bounds(shape) for shape in reference.shapes if _has_area(shape) and shape.element.xpath(
        "./p:spPr/a:solidFill | ./p:spPr/a:gradFill"
    ) and shape.width * shape.height < .45 * canvas[0] * canvas[1]]
    empty = []
    for row in regions:
        if row.shape.shape_id in used_ids or row.text not in prompts:
            continue
        candidates = [panel for panel in panels if _contains(panel, row.bounds)
                      and not overlaps_content(panel, [region.bounds for region in used], canvas)]
        if candidates:
            empty.append(min(candidates, key=lambda panel: panel[2] * panel[3]))
    return empty


def copy_image_links(element, source, target):
    """The copied XML may use only embedded (or already packaged) image relationships."""
    for node in list(element.iter()):
        if node.tag in {qn("a:hlinkClick"), qn("a:hlinkMouseOver")}:
            node.getparent().remove(node)
            continue
        for attribute, value in list(node.attrib.items()):
            if not attribute.startswith(RELATIONSHIP_NS):
                continue
            relation = source.part.rels.get(value)
            if relation is not None and relation.reltype == RT.IMAGE and not relation.is_external:
                if source.part.package is target.part.package:
                    node.set(attribute, target.part.relate_to(relation.target_part, RT.IMAGE))
                else:
                    try:
                        _, link = target.part.get_or_add_image_part(BytesIO(relation.target_part.blob))
                        node.set(attribute, link)
                    except (OSError, ValueError):
                        del node.attrib[attribute]
            else:
                del node.attrib[attribute]


def _append_shape(target, element, *, art=False):
    next_id = target.shapes._next_shape_id
    for offset, props in enumerate(element.xpath(".//p:cNvPr")):
        props.set("id", str(next_id + offset))
    if art:
        props = element.xpath("./*/p:cNvPr")[0]
        props.set("name", ART_PREFIX + (props.get("name") or "图形"))
    target.shapes._spTree.insert_element_before(element, "p:extLst")
    return target.shapes[-1]


def _clean_graphic(element, selected_ids=()):
    if element.tag not in GRAPHICS or element.xpath("./*/p:nvPr/p:ph"):
        return False
    properties = element.xpath("./*/p:cNvPr")
    if properties and properties[0].get("id") in selected_ids:
        return False
    if element.tag == qn("p:grpSp"):
        keep = False
        for child in list(element):
            if child.tag in {qn("p:nvGrpSpPr"), qn("p:grpSpPr")}:
                continue
            if _clean_graphic(child, selected_ids):
                keep = True
            else:
                element.remove(child)
        return keep
    if element.tag == qn("p:pic") and not element.xpath(".//a:blip[@r:embed]"):
        return False
    if is_media(element):
        # Remove media descriptors from the clone. The embedded poster remains a static picture.
        properties = element.find(f"{qn('p:nvPicPr')}/{qn('p:nvPr')}")
        for child in list(properties):
            properties.remove(child)
    for text in element.xpath("./p:txBody"):
        textbox = element.xpath('./p:nvSpPr/p:cNvSpPr[@txBox="1"]')
        if textbox and not element.xpath("./p:spPr/a:solidFill | ./p:spPr/a:gradFill | ./p:spPr/a:blipFill | ./p:spPr/a:ln"):
            return False
        # Keep an empty body for native text-capable shapes.
        for paragraph in text.xpath("./a:p"):
            text.remove(paragraph)
        text.append(OxmlElement("a:p"))
    return True


def apply_visuals(reference, target, selected_regions, *, protected=(), canvas=None, omit_panels=()):
    if reference is None:
        return
    for name in ("showMasterSp",):
        value = reference.element.get(name)
        if value is not None:
            target.element.set(name, value)
    for path, container, before in (
        ("./p:cSld/p:bg", target.element.cSld, "p:spTree"),
        ("./p:clrMapOvr", target.element, "p:transition"),
    ):
        for original in reference.element.xpath(path):
            copied = deepcopy(original)
            copy_image_links(copied, reference, target)
            existing = container.find(original.tag)
            if existing is not None:
                container.replace(existing, copied)
            else:
                container.insert_element_before(copied, before, "p:timing", "p:extLst")
    append_artwork(reference, target, protected=protected, canvas=canvas, selected_regions=selected_regions,
                   omit_panels=omit_panels)


def append_artwork(reference, target, *, protected=(), canvas=None, scale=(1, 1), behind=False, selected_regions=(),
                   omit_panels=()):
    count = 0
    selected_ids = {str(r.shape.shape_id) for r in selected_regions}
    roots = {r.root_id for r in selected_regions}
    for shape in reference.shapes:
        bounds = tuple(round(value * factor) for value, factor in zip(_bounds(shape), scale * 2)) if _has_area(shape) else None
        visible = tuple(round(value * factor) for value, factor in zip(artwork_bounds(shape), scale * 2)) if bounds else None
        if bounds and any(_contains(panel, bounds) for panel in omit_panels):
            continue
        backplate = bool(visible and shape.element.tag == qn("p:sp") and any(
            visible[0] <= x and visible[1] <= y and visible[0] + visible[2] >= x + w and
            visible[1] + visible[3] >= y + h and visible[2] * visible[3] > 1.3 * w * h
            for x, y, w, h in (r.bounds for r in selected_regions)))
        if visible and canvas and shape.shape_id not in roots and not backplate and overlaps_content(visible, protected, canvas):
            continue
        copied = deepcopy(shape.element)
        if _clean_graphic(copied, selected_ids):
            copy_image_links(copied, reference, target)
            if copied.tag == qn("p:pic") and not any(node.get(qn("r:embed")) for node in copied.iter(qn("a:blip"))):
                continue
            art = _append_shape(target, copied, art=True)
            if scale != (1, 1) and bounds:
                art.left, art.top, art.width, art.height = bounds
            if behind:
                tree = target.shapes._spTree
                tree.remove(copied)
                tree.insert(2 + count, copied)
            count += 1
    return count


def match_slots(reference, deck, items, defaults, parked, *, role="bullets"):
    """Choose a compatible combination of sample and fallback rectangles."""
    options = text_regions(reference, deck)
    if not options:
        return [None] * len(items)
    title = preferred_title(reference, options, role)
    body = [region for region in options if region != title and
            (role == "divider" or not NUMBER.fullmatch(region.text))]
    if len(items) == 3:
        body.sort(key=lambda region: (region.bounds[0], region.bounds[1]))
    elif role in {"cover", "closing"}:
        body.sort(key=lambda region: (region.root_id != region.shape.shape_id,
                                     not bool(BODY_PROMPT.search(region.text)), region.bounds[1]))
    else:
        body.sort(key=lambda region: (not bool(BODY_PROMPT.search(region.text)), region.bounds[1], region.bounds[0]))
    picks = [title if item.name == "title" else (body.pop(0) if body else None) for item in items]

    def overlaps(first, second):
        x, y, width, height = first
        a, b, other_width, other_height = second
        return x < a + other_width and a < x + width and y < b + other_height and b < y + height

    choices = []
    for use in product(*[(True, False) if shape is not None else (False,) for shape in picks]):
        if not any(use):
            continue
        boxes = [region.bounds if take else default for region, take, default in zip(picks, use, defaults)]
        if any(
            x < 0 or y < 0 or x + width > deck.slide_width or y + height > deck.slide_height
            for x, y, width, height in boxes
        ):
            continue
        if any(overlaps(box, other) for i, box in enumerate(boxes) for other in boxes[i + 1:] + parked):
            continue
        choices.append(use)
    if not choices:
        return [None] * len(items)
    use = max(choices, key=lambda flags: (sum(flags), flags[0]))
    return [shape if keep else None for shape, keep in zip(picks, use)]


def reuse_text_shape(target, reference, shape):
    copied = deepcopy(shape.element)
    copy_image_links(copied, reference, target)
    if shape.is_placeholder:
        # Replace the auto-added instance of the same layout placeholder.
        existing = next(
            (slot for slot in target.placeholders if slot.placeholder_format.idx == shape.placeholder_format.idx), None,
        )
        if existing is not None:
            existing.element.getparent().remove(existing.element)
    return _append_shape(target, copied)


def sample_run(shape):
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if run.text.strip():
                return paragraph._p.pPr, run._r.rPr
    return None, None


