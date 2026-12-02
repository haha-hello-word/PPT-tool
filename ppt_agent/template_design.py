"""Reuse the visual parts of a reference slide while replacing sample content."""

from copy import deepcopy
from io import BytesIO
from itertools import product
import re

from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.shapes.picture import Picture

ART_PREFIX = "模板装饰 · "
GRAPHICS = {qn(f"p:{name}") for name in ("sp", "pic", "grpSp", "cxnSp")}
RELATIONSHIP_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _bounds(shape):
    return shape.left, shape.top, shape.width, shape.height


def _has_area(shape):
    return all(value is not None for value in _bounds(shape)) and shape.width > 0 and shape.height > 0


def is_embedded_picture(shape):
    return isinstance(shape, Picture) and shape.element.tag == qn("p:pic") and any(
        blip.get(qn("r:embed")) for blip in shape.element.iter(qn("a:blip"))
    )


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


def _text_slots(slide, deck):
    return [
        shape for shape in slide.shapes
        if shape.has_text_frame and shape.text.strip() and _has_area(shape)
        and shape.width >= deck.slide_width * .15 and shape.height >= deck.slide_height * .035
    ]


def is_closing_title(heading):
    return bool(re.search(r"^总结|^结论|^小结|^材料回顾|^要点回顾|^致谢|谢谢|感谢|^答疑|^问答|^q\s*&\s*a|^thank|^conclusion|^summary|^recap|^closing", heading, re.I))


def _profile(slide, deck):
    slots = _text_slots(slide, deck)
    title = slide.shapes.title
    if title is None and slots:
        title = min(slots, key=lambda item: (item.top, -item.width))
    heading = title.text.split("\n", 1)[0].strip() if title is not None else ""
    bodies = [shape for shape in slots if title is None or shape.shape_id != title.shape_id]
    columns = any(
        (a.left + a.width <= b.left or b.left + b.width <= a.left)
        and min(a.top + a.height, b.top + b.height) - max(a.top, b.top) >= .2 * min(a.height, b.height)
        for index, a in enumerate(bodies) for b in bodies[index + 1:]
    )
    chart = any(shape.has_chart or shape.has_table for shape in slide.shapes)
    picture = any(is_embedded_picture(shape) and _has_area(shape)
                  and .10 <= shape.width * shape.height / (deck.slide_width * deck.slide_height) <= .75
                  for shape in slide.shapes)
    kind = slide.slide_layout.name.strip().casefold()
    cover = bool(re.search(r"封面|题名|^title slide$|^cover\b", kind) or re.search(r"^封面|^cover\b", heading, re.I))
    return slots, cover, is_closing_title(heading), chart, columns, picture


def slide_role(slide, deck, page):
    slots, cover, closing, chart, columns, picture = _profile(slide, deck)
    if chart:
        return "column_chart"
    if closing:
        return "closing"
    if columns:
        return "two_columns"
    if cover or (page == 1 and sum(len(shape.text.strip()) for shape in slots) < 150):
        return "cover"
    return "picture" if picture else "bullets"


def reference_slide(examples, deck, page, role, *, has_picture=False):
    if not examples:
        return None
    ranking = []
    for index, slide in enumerate(examples):
        slots, cover, closing, chart, columns, picture = _profile(slide, deck)
        if role == "cover":
            fit = 12 * cover + 2 * (index == 0) - 7 * chart - 4 * closing - 3 * columns
        elif role == "column_chart":
            fit = 12 * chart - 5 * cover - 5 * closing
        elif role == "two_columns":
            fit = 12 * columns - 8 * chart - 5 * cover - 5 * closing
        elif role == "closing":
            fit = 12 * closing - 5 * cover - 8 * chart
        else:
            fit = 6 * (picture and (has_picture or role == "picture")) - 8 * chart - 6 * closing - 6 * cover - 2 * columns
            if index == 0 and len(examples) > 1:
                fit -= 2
        ranking.append((fit + min(len(slots), 2), slide))
    best = max(score for score, _ in ranking)
    matching = [slide for score, slide in ranking if score == best]
    return matching[(page - 1) % len(matching)]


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


def _clean_graphic(element):
    if element.tag not in GRAPHICS or element.xpath("./*/p:nvPr/p:ph"):
        return False
    if element.tag == qn("p:grpSp"):
        keep = False
        for child in list(element):
            if child.tag in {qn("p:nvGrpSpPr"), qn("p:grpSpPr")}:
                continue
            if _clean_graphic(child):
                keep = True
            else:
                element.remove(child)
        return keep
    if element.tag == qn("p:pic") and not element.xpath(".//a:blip[@r:embed]"):
        return False
    for text in element.xpath("./p:txBody"):
        textbox = element.xpath('./p:nvSpPr/p:cNvSpPr[@txBox="1"]')
        if textbox and not element.xpath("./p:spPr/a:solidFill | ./p:spPr/a:gradFill | ./p:spPr/a:blipFill | ./p:spPr/a:ln"):
            return False
        # Keep an empty body for native text-capable shapes.
        for paragraph in text.xpath("./a:p"):
            text.remove(paragraph)
        text.append(OxmlElement("a:p"))
    return True


def apply_visuals(reference, target, selected_slots, *, protected=(), canvas=None):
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
    append_artwork(reference, target, selected_slots, protected=protected, canvas=canvas)


def append_artwork(reference, target, selected_slots=(), *, protected=(), canvas=None, scale=(1, 1), behind=False):
    count = 0
    for shape in reference.shapes:
        if shape.shape_id in selected_slots:
            continue
        bounds = tuple(round(value * factor) for value, factor in zip(_bounds(shape), scale * 2)) if _has_area(shape) else None
        if behind and protected and bounds and canvas and bounds[2] * bounds[3] >= .65 * canvas[0] * canvas[1]:
            # Large graphics act as backgrounds and can conceal the source deck's text contrast.
            continue
        if bounds and canvas and overlaps_content(bounds, protected, canvas):
            continue
        copied = deepcopy(shape.element)
        if _clean_graphic(copied):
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


def match_slots(reference, deck, items, defaults, parked):
    """Choose a compatible combination of sample and fallback rectangles."""
    options = _text_slots(reference, deck)
    if not options:
        return [None] * len(items)
    title = reference.shapes.title
    if title is None or all(shape.shape_id != title.shape_id for shape in options):
        title = min(options, key=lambda shape: (shape.top, -shape.width))
    body = [shape for shape in options if shape.shape_id != title.shape_id]
    body.sort(key=lambda shape: (shape.left, shape.top) if len(items) == 3 else (shape.top, shape.left))
    picks = [title if item.name == "title" else (body.pop(0) if body else None) for item in items]

    def overlaps(first, second):
        x, y, width, height = first
        a, b, other_width, other_height = second
        return x < a + other_width and a < x + width and y < b + other_height and b < y + height

    choices = []
    for use in product(*[(True, False) if shape is not None else (False,) for shape in picks]):
        if not any(use):
            continue
        boxes = [_bounds(shape) if take else default for shape, take, default in zip(picks, use, defaults)]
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


