"""Approximate previews of the course theme, using the saved deck snapshot."""

from functools import lru_cache
from io import BytesIO
from itertools import combinations
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

from ppt_agent.layouts import BACKGROUND
from ppt_agent.local_edits import permitted_template_bleed
from ppt_agent.schemas import GEOMETRY_FIELDS, Change, ChartSeries, CheckReport, DeckSnapshot, Finding
from ppt_agent.template_design import ART_PREFIX
from ppt_agent.template_preview import ArtLayer

EMU_PER_POINT = 12_700


def _wrap(line: str, font: ImageFont.FreeTypeFont, width: int) -> list[str]:
    if not line:
        return [""]
    lines = []
    current = ""
    for character in line:
        if current and font.getlength(current + character) > width:
            lines.append(current)
            current = ""
        current += character
    lines.append(current)
    return lines


def _draw_chart(draw, series: ChartSeries, bounds: tuple[int, ...], font, color) -> None:
    left, top, width, height = bounds
    chart_left, chart_top = left + 44, top + 16
    chart_width, chart_height = width - 60, height - 46
    if chart_width <= 0 or chart_height <= 0:
        return
    low = min(0, *series.values)
    high = max(0, *series.values)
    step = chart_width / len(series.values)

    def ordinate(value: float) -> int:
        scale = max(abs(low), abs(high), 1.0)
        span = high / scale - low / scale or 1.0
        return round(chart_top + (high / scale - value / scale) / span * chart_height)

    baseline = ordinate(0)
    draw.line((chart_left, baseline, chart_left + chart_width, baseline), fill="#64748b")
    if font is not None:
        draw.text((left, top), series.unit, fill="#172840", font=font)
    for index, (label, value) in enumerate(zip(series.categories, series.values, strict=True)):
        middle = chart_left + (index + 0.5) * step
        end = ordinate(value)
        draw.rectangle(
            (round(middle - step * 0.28), min(end, baseline),
             round(middle + step * 0.28), max(end, baseline)),
            fill=color or "#2067ad",
        )
        if font is not None:
            draw.text((round(middle), chart_top + chart_height + 5), label, font=font, fill="#172840", anchor="mt")


def make_preview(
    snapshot: DeckSnapshot, slide_id: int, font_path: Path | None, *, font_index: int = 0,
) -> tuple[Image.Image, list[int]]:
    """Return an approximate image and the IDs of text boxes with measured overflow."""
    image, overflow = _preview(snapshot, slide_id, font_path, font_index)
    return image, list(overflow)


def highlight_selection(image, deck, slide_id, selected_ids):
    """Draw a visible UI-only outline and object ID at the preview's final size."""
    slide = next(slide for slide in deck.slides if slide.slide_id == slide_id)
    sx, sy = image.width / deck.width_emu, image.height / deck.height_emu
    draw = ImageDraw.Draw(image)
    for shape in slide.shapes:
        if shape.shape_id not in selected_ids:
            continue
        x, y, width, height = shape.bounds_emu
        left, top = max(0, round(x * sx)), max(0, round(y * sy))
        right, bottom = min(image.width - 1, round((x + width) * sx)), min(image.height - 1, round((y + height) * sy))
        if left > right or top > bottom:
            continue
        draw.rectangle((max(0, left - 1), max(0, top - 1), min(image.width - 1, right + 1),
                        min(image.height - 1, bottom + 1)), outline="white", width=4)
        draw.rectangle((left, top, right, bottom), outline="#0873df", width=2)
        label = str(shape.shape_id)
        if right - left >= len(label) * 7 + 8 and bottom - top >= 17:
            draw.rectangle((left, top, left + len(label) * 7 + 6, top + 16), fill="#0873df")
            draw.text((left + 3, top + 1), label, fill="white")


@lru_cache(maxsize=2)
def _font_bytes(path: Path, modified_ns: int) -> bytes:
    return path.read_bytes()


def _text_layout(text, font, width, size):
    spacing = round(size * 1.2)
    lines = [chunk for line in text.split("\n") for chunk in _wrap(line, font, width)]
    height = (len(lines) - 1) * spacing + font.getbbox(lines[-1], anchor="lt")[3]
    return lines, spacing, height, max(font.getlength(line) for line in lines)


def fitting_font_sizes(snapshot, findings, font_path, font_index) -> dict[tuple[int, str], int]:
    """Return smaller native font sizes for overflow, keeping the original text."""
    if font_path is None:
        return {}
    overflow = {(item.slide_id, item.shape_id) for item in findings if item.code == "overflow"}
    data = _font_bytes(font_path, font_path.stat().st_mtime_ns)
    scale = 1280 / snapshot.width_emu
    sizes = {}
    for page, slide in enumerate(snapshot.slides, 1):
        for shape in slide.shapes:
            if (slide.slide_id, shape.shape_id) not in overflow:
                continue
            width, height = (round(value * scale) for value in shape.bounds_emu[2:])
            for points in range(int(shape.font_size_pt) - 1, 8, -1):
                size = max(1, round(points * EMU_PER_POINT * scale))
                font = ImageFont.truetype(BytesIO(data), size, index=font_index)
                _, _, used_height, used_width = _text_layout(shape.text, font, width, size)
                if used_width <= width and used_height <= height:
                    sizes[page, shape.name] = points
                    break
    return sizes


def _paint_art(image, art, scale):
    x, y, width, height = (round(value * scale) for value in art.bounds)
    left, top = max(0, x), max(0, y)
    right, bottom = min(image.width, x + width), min(image.height, y + height)
    if left >= right or top >= bottom:
        return
    if art.pixels:
        try:
            with Image.open(BytesIO(art.pixels)) as raw:
                raster = raw.convert("RGBA")
                a, b, c, d = art.crop
                a, b, c, d = max(0, a), max(0, b), max(0, c), max(0, d)
                if a + c >= 1 or b + d >= 1:
                    return
                source_x, source_y = a * raster.width, b * raster.height
                step_x, step_y = (1 - a - c) * raster.width / width, (1 - b - d) * raster.height / height
                visible = raster.transform((right - left, bottom - top), Image.Transform.EXTENT, (
                    source_x + (left - x) * step_x, source_y + (top - y) * step_y,
                    source_x + (right - x) * step_x, source_y + (bottom - y) * step_y,
                ), Image.Resampling.BICUBIC)
                image.paste(visible, (left, top), visible)
        except (OSError, ValueError, Image.DecompressionBombError):
            return
    elif art.color:
        draw = ImageDraw.Draw(image)
        if art.ellipse:
            draw.ellipse((x, y, x + width - 1, y + height - 1), fill=art.color)
        else:
            draw.rectangle((left, top, right - 1, bottom - 1), fill=art.color)


def _preview(snapshot, slide_id, font_path, font_index):
    slide = next(slide for slide in snapshot.slides if slide.slide_id == slide_id)
    scale = 1280 / snapshot.width_emu
    image = Image.new("RGB", (1280, round(snapshot.height_emu * scale)), slide.background or BACKGROUND)
    if slide._background_image:
        _paint_art(image, ArtLayer((0, 0, snapshot.width_emu, snapshot.height_emu), slide._background_image), scale)
    for art in slide._master_art:
        _paint_art(image, art, scale)
    draw = ImageDraw.Draw(image)
    overflow = {}
    font_data = _font_bytes(font_path, font_path.stat().st_mtime_ns) if font_path is not None else None

    def scaled_font(size):
        return ImageFont.truetype(BytesIO(font_data), size, index=font_index)

    for shape in slide.shapes:
        if shape.shape_id in slide._slide_art:
            for art in slide._slide_art[shape.shape_id]:
                _paint_art(image, art, scale)
            continue
        left, top, width, height = (round(value * scale) for value in shape.bounds_emu)
        if shape.kind == "media" and width > 0 and height > 0:
            draw.rectangle((left, top, left + width, top + height), fill="#172840")
            x, y = left + width // 2, top + height // 2
            radius = max(2, min(18, width // 5, height // 5))
            draw.polygon(((x - radius, y - radius), (x - radius, y + radius), (x + radius, y)), fill="white")
            continue
        if shape.chart_background and width > 0 and height > 0:
            draw.rectangle((left, top, left + width, top + height), fill=shape.chart_background)
        if shape.chart_series:
            font = scaled_font(16) if font_data is not None else None
            _draw_chart(draw, shape.chart_series, (left, top, width, height), font, shape.color)
        if shape.image_sha256 and width > 0 and height > 0:
            with Image.open(BytesIO(snapshot._images[shape.image_sha256])) as asset:
                raster = asset.convert("RGBA")
                raster.thumbnail((min(width, 1280), min(height, image.height)), Image.Resampling.LANCZOS)
                image.paste(raster, (left + (width - raster.width) // 2, top + (height - raster.height) // 2), raster)
        if font_data is None or shape.kind != "text" or not shape.text or shape.font_size_pt is None:
            continue
        size = max(1, round(shape.font_size_pt * EMU_PER_POINT * scale))
        font = scaled_font(size)
        lines, spacing, required_height, required_width = _text_layout(shape.text, font, width, size)
        excess = max(required_height - height, required_width - width)
        if excess > 0:
            overflow[shape.shape_id] = excess
        for index, line in enumerate(lines):
            line_top = top + index * spacing
            if line_top >= image.height:
                break
            draw.text((left, line_top), line, font=font, fill=shape.color or "#172840", anchor="lt")
    return image, overflow


def _outside(bounds, deck: DeckSnapshot) -> tuple[int, int, int, int]:
    left, top, width, height = bounds
    return tuple(max(value, 0) for value in (
        -left, -top, left + width - deck.width_emu, top + height - deck.height_emu,
    ))


def check_edit(
    before: DeckSnapshot, after: DeckSnapshot, changes: list[Change], changed_parts: list[str],
    *, font_path: Path | None, font_index: int = 0, generated: bool = False,
) -> CheckReport:
    if (before.width_emu, before.height_emu) != (after.width_emu, after.height_emu):
        raise ValueError("候选更改了画布大小")
    expected = before.model_dump()
    objects = {
        (slide["slide_id"], shape["shape_id"]): shape
        for slide in expected["slides"] for shape in slide["shapes"]
    }
    for change in changes:
        shape = objects[change.target.key]
        if change.field in GEOMETRY_FIELDS:
            bounds = list(shape["bounds_emu"])
            field_index = GEOMETRY_FIELDS.index(change.field)
            bounds[field_index] = change.after
            shape["bounds_emu"] = tuple(bounds)
        else:
            shape[change.field] = change.after.model_dump() if isinstance(change.after, ChartSeries) else change.after
            if change.field == "font_families":
                shape["font_name"] = change.after[0]
            if change.field == "run_font_sizes":
                shape["font_size_pt"] = change.after[0] / 100
    if expected != after.model_dump() or not changed_parts:
        raise ValueError("候选的结构差异与补丁不一致")

    original_shapes = {
        (slide.slide_id, shape.shape_id): shape
        for slide in before.slides for shape in slide.shapes
    }
    findings = []
    for slide in after.slides:
        for shape in slide.shapes:
            original = original_shapes[slide.slide_id, shape.shape_id]
            old = _outside(original.bounds_emu, before)
            new = _outside(shape.bounds_emu, after)
            excess = max(current - previous for previous, current in zip(old, new, strict=True))
            if excess > 0 and not (generated and permitted_template_bleed(original, shape, before)):
                findings.append(Finding(
                    code="out_of_bounds", slide_id=slide.slide_id, shape_id=shape.shape_id,
                    excess=excess, unit="EMU",
                ))

    unverified = ["真实 PowerPoint 渲染效果"]
    affected = {c.target.slide_id for c in changes if c.field != "chart_series"}
    fields_by_target = {}
    for change in changes:
        fields_by_target.setdefault(change.target.key, set()).add(change.field)
    photo_moves = {key for key, fields in fields_by_target.items()
                   if fields <= {"left", "top"} and original_shapes[key].kind == "picture"}
    pages = {slide.slide_id: page for page, slide in enumerate(after.slides, 1)}
    moved = {c.target.key for c in changes if c.field in GEOMETRY_FIELDS
             and (generated or original_shapes[c.target.key].kind == "chart")} | photo_moves
    if moved:
        old_pairs = _overlap_areas(before)
        for (slide_id, first, second), area in _overlap_areas(after).items():
            excess = area - old_pairs.get((slide_id, first, second), 0)
            if excess > 0:
                for shape_id in (first, second):
                    if (slide_id, shape_id) in photo_moves:
                        warning = f"第 {pages[slide_id]} 页图片 {shape_id} 与其他对象重叠，请核对遮挡。"
                        if warning not in unverified:
                            unverified.append(warning)
                    elif (slide_id, shape_id) in moved:
                        findings.append(Finding(
                            code="overlap", slide_id=slide_id, shape_id=shape_id,
                            excess=excess, unit="EMU²",
                        ))
    if font_path is not None:
        resize_only = (
            {change.target.key for change in changes if change.field == "run_font_sizes"}
            - {change.target.key for change in changes if change.field != "run_font_sizes"}
        )
        for finding in _text_findings(after, affected, font_path, font_index, before):
            if (finding.slide_id, finding.shape_id) in resize_only:
                unverified.append(f"第 {pages[finding.slide_id]} 页对象 {finding.shape_id} 可能溢出。确认前请检查字号和文字框。")
            else:
                findings.append(finding)
    elif affected:
        unverified.append("文本排版测量")
    if any(change.field == "font_families" for change in changes):
        unverified.append("请核对换字体后的换行和字形")
    if findings:
        raise LayoutError(findings)
    return CheckReport(changes=changes, changed_parts=changed_parts, unverified=unverified)


class LayoutError(ValueError):
    def __init__(self, findings: list[Finding]):
        self.findings = findings
        names = {"overflow": "文字溢出", "out_of_bounds": "对象越界", "overlap": "内容区重叠"}
        details = "；".join(
            f"{f.slide_id}/{f.shape_id} {names[f.code]}（{f.excess:g} {f.unit}）" for f in findings
        )
        super().__init__(f"候选新增或加重排版问题：{details}")


def _text_findings(after, slide_ids, font_path, font_index, before=None):
    findings = []
    for slide_id in sorted(slide_ids):
        old = _preview(before, slide_id, font_path, font_index)[1] if before is not None else {}
        new = _preview(after, slide_id, font_path, font_index)[1]
        for shape_id, amount in new.items():
            if amount > old.get(shape_id, 0):
                findings.append(Finding(
                    code="overflow", slide_id=slide_id, shape_id=shape_id, excess=amount, unit="px",
                ))
    return findings


def _overlap_areas(snapshot: DeckSnapshot) -> dict[tuple[int, int, int], int]:
    areas = {}
    for slide in snapshot.slides:
        items = [shape for shape in slide.shapes if not shape.name.startswith(ART_PREFIX)
                 and (shape.text or shape.kind == "chart" or shape.image_sha256)]
        for first, second in combinations(sorted(items, key=lambda shape: shape.shape_id), 2):
            x, y, width, height = first.bounds_emu
            a, b, other_width, other_height = second.bounds_emu
            common_width = min(x + width, a + other_width) - max(x, a)
            common_height = min(y + height, b + other_height) - max(y, b)
            if common_width > 0 and common_height > 0:
                areas[slide.slide_id, first.shape_id, second.shape_id] = common_width * common_height
    return areas


def check_generation(snapshot: DeckSnapshot, font_path: Path | None, font_index: int) -> None:
    findings = _text_findings(
        snapshot, {slide.slide_id for slide in snapshot.slides}, font_path, font_index,
    ) if font_path is not None else []
    for slide in snapshot.slides:
        for shape in slide.shapes:
            if shape.name.startswith(ART_PREFIX):
                continue
            excess = max(_outside(shape.bounds_emu, snapshot))
            if excess > 0:
                findings.append(Finding(
                    code="out_of_bounds", slide_id=slide.slide_id, shape_id=shape.shape_id,
                    excess=excess, unit="EMU",
                ))
    for (slide_id, shape_id, _), area in _overlap_areas(snapshot).items():
        findings.append(Finding(
            code="overlap", slide_id=slide_id, shape_id=shape_id, excess=area, unit="EMU²",
        ))
    if findings:
        raise LayoutError(findings)
