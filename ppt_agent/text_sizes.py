"""Read effective PowerPoint text run sizes in the native hundredths-of-a-point unit."""

from pptx.oxml.ns import qn

from ppt_agent.templates import BODY_TYPES, TITLE_TYPES


def _size(properties):
    if properties is not None:
        value = properties.get("sz", "")
        if value.isdecimal():
            size = int(value)
            if 100 <= size <= 400000:
                return size
    return None


def _default(properties):
    return _size(properties.find(qn("a:defRPr"))) if properties is not None else None


def _level(paragraph):
    properties = paragraph._p.pPr
    return properties.lvl if properties is not None else 0


def _style_size(style, level):
    if style is None:
        return None
    return _default(style.find(qn(f"a:lvl{level + 1}pPr"))) or _default(style.find(qn("a:defPPr")))


def _inherited_size(shape, level):
    placeholder = shape
    while placeholder is not None:
        if placeholder.has_text_frame:
            frame = placeholder.text_frame
            if placeholder is not shape:
                inherited = next((p for p in frame.paragraphs if _level(p) == level), None)
                if inherited is not None and (size := _default(inherited._p.pPr)) is not None:
                    return size
            size = _style_size(frame._txBody.find(qn("a:lstStyle")), level)
            if size is not None:
                return size
        placeholder = getattr(placeholder, "_base_placeholder", None) if placeholder.is_placeholder else None
    slide = shape.part.slide
    master_styles = slide.slide_layout.slide_master.element.find(qn("p:txStyles"))
    category = "otherStyle"
    if shape.is_placeholder:
        kind = shape.placeholder_format.type
        if kind in TITLE_TYPES:
            category = "titleStyle"
        elif kind in BODY_TYPES:
            category = "bodyStyle"
    master = master_styles.find(qn(f"p:{category}")) if master_styles is not None else None
    default = slide.part.package.presentation_part._element.find(qn("p:defaultTextStyle"))
    return _style_size(master, level) or _style_size(default, level) or 1800


def text_run_sizes(shape):
    """Return runs and their effective sizes, including inherited paragraph/master sizes."""
    result = []
    fallback = {}
    for paragraph in shape.text_frame.paragraphs:
        if not paragraph.runs:
            continue
        default = _default(paragraph._p.pPr)
        for run in paragraph.runs:
            size = _size(run._r.rPr) or default
            if size is None:
                level = _level(paragraph)
                if level not in fallback:
                    fallback[level] = _inherited_size(shape, level)
                size = fallback[level]
            result.append((run._r, size))
    return result
