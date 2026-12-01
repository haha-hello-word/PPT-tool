"""Style and layout information extracted from an adopted PowerPoint template."""

from dataclasses import dataclass
from io import BytesIO

from PIL import Image, ImageStat

from ppt_agent.template_design import is_media, template_page_map
from ppt_agent.template_preview import background_design, inherited_art_sources, run_color, shape_art, theme_palette
from ppt_agent.templates import open_template, template_style
from ppt_agent.themes import RGB


STYLE_TONES = {
    "卡通校园": "面向学习者，用清楚的主题、示例和行动提示组织内容，语气活泼。",
    "人物演讲": "围绕一个主张组织短标题与可口述的要点，使用对比或事例推进。",
    "学术答辩": "优先组织研究问题、方法、证据、结论与局限。",
    "商务汇报": "先给结论，再给支撑数据、影响和下一步。",
    "科技产品": "按问题、方案、关键技术与效果组织，优先呈现可核验数据。",
}

ROLE_LABELS = {"cover": "封面", "bullets": "正文", "two_columns": "双栏", "column_chart": "图表",
               "picture": "图文", "closing": "收尾", "agenda": "目录", "divider": "章节", "summary": "摘要", "risk": "风险"}


@dataclass(frozen=True)
class TemplateProfile:
    name: str
    style: str
    tone: str
    accent: RGB
    background: RGB
    page_types: tuple[str, ...]
    page_map: dict[str, tuple[int, ...]]
    media_count: int

    def summary(self):
        if not self.page_map:
            return "模板提供母版和占位符。生成时会按版式填充。"
        roles = " · ".join(f"{ROLE_LABELS[role]}第 {pages[0]} 页" for role, pages in self.page_map.items())
        media = f"\n识别到 {self.media_count} 个媒体对象。生成稿仅复用可用的静态封面图。" if self.media_count else ""
        return f"{self.style} · 原版式填充\n优先使用 {roles}{media}"


def rgb_background(color, raster):
    if raster:
        try:
            with Image.open(BytesIO(raster)) as image:
                pixels = image.convert("RGB").resize((32, 32))
                return tuple(round(value) for value in ImageStat.Stat(pixels).median)
        except (OSError, ValueError, Image.DecompressionBombError):
            pass
    return color


def color_contrast(first, second):
    def luminance(color):
        values = [channel / 255 for channel in color]
        linear = [value / 12.92 if value <= .04045 else ((value + .055) / 1.055) ** 2.4 for value in values]
        return sum(value * weight for value, weight in zip(linear, (.2126, .7152, .0722)))

    dark, light = sorted((luminance(first), luminance(second)))
    return (light + .05) / (dark + .05)


def authored_background(slide, deck, palette):
    for shape in reversed(inherited_art_sources(slide) + list(slide.shapes)):
        if (shape.width or 0) < .8 * deck.slide_width or (shape.height or 0) < .8 * deck.slide_height:
            continue
        for layer in reversed(shape_art(shape, palette)):
            if layer.bounds[2] >= .8 * deck.slide_width and layer.bounds[3] >= .8 * deck.slide_height:
                if color := rgb_background(layer.color, layer.pixels):
                    return color
    return rgb_background(*background_design(slide, palette))


def describe_template(raw, name, *, style=None):
    deck = open_template(raw)
    style = style or template_style(name)
    slides = list(deck.slides)
    page_map = template_page_map(slides, deck)
    # A title-only POTX still provides a master and a native layout.
    example = slides[page_map["cover"][0] - 1] if page_map else deck.slides.add_slide(deck.slide_layouts[0])
    palette = theme_palette(example)
    background = authored_background(example, deck, palette) or palette.get("bg1") or (247, 249, 253)
    cover = example
    title_color = None
    for slide in [cover, *slides[1:5]]:
        colors = theme_palette(slide)
        text_shape = next((shape for shape in slide.shapes if shape.has_text_frame and shape.text.strip()), None)
        if text_shape is None:
            continue
        for paragraph in text_shape.text_frame.paragraphs:
            for run in paragraph.runs:
                color = run_color(run._r.rPr, colors) if run.text.strip() else None
                if color and max(color) - min(color) >= 24 and color_contrast(color, background) >= 3.4:
                    title_color = color
                    break
            if title_color:
                break
        if title_color:
            break
    accent = title_color or palette.get("accent1") or palette.get("tx2") or (79, 129, 189)
    media_count = sum(is_media(element) for slide in slides for element in slide.element.xpath(".//p:pic"))
    return TemplateProfile(name, style, STYLE_TONES.get(style, "以清楚的标题和简洁的要点组织材料。"),
                           accent, background, tuple(page_map), page_map, media_count)
