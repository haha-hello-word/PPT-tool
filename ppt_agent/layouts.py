"""Layout components for the native course slide themes."""

from dataclasses import dataclass

from pptx.util import Inches

from ppt_agent.schemas import SlideSpec
from ppt_agent.themes import RGB, THEMES, Theme

WIDTH = 12_192_000
HEIGHT = 6_858_000
FONT_NAME = "Noto Sans CJK SC"
BACKGROUND = THEMES["course"].background
COVER_TEXT = (250, 253, 255)
COVER_MUTED = (222, 239, 248)


def dark_cover(slide: SlideSpec, theme: Theme) -> bool:
    return slide.layout == "cover" and theme != THEMES["course"]


@dataclass(frozen=True)
class TextBox:
    name: str
    text: str
    position: tuple[int, int, int, int]
    font_size: int
    color: RGB
    bold: bool = False


def box(x: float, y: float, width: float, height: float) -> tuple[int, int, int, int]:
    return Inches(x), Inches(y), Inches(width), Inches(height)


def _bullets(items: list[str]) -> str:
    return "\n".join(f"•  {item}" for item in items)


def text_boxes(slide: SlideSpec, theme: Theme, has_picture: bool) -> list[TextBox]:
    x = theme.edge
    full = 13.33 - 2 * x
    body_width = 6.6 - x if has_picture else full
    if slide.layout == "cover":
        return [
            TextBox("title", slide.title, box(x, theme.cover_y, body_width, 2.05), 36 if has_picture else 44,
                    COVER_TEXT if dark_cover(slide, theme) else theme.cover_ink, True),
            TextBox("body", "\n".join(slide.body), box(x, 4.10, body_width, 2.05), 20,
                    COVER_MUTED if dark_cover(slide, theme) else theme.ink),
        ]

    title = TextBox("title", slide.title, box(x, .50, full, 1.25), 30, theme.accent, True)
    if slide.layout == "column_chart":
        return [title, TextBox("body", "\n".join(slide.body), box(x, 1.82, full, .85), 18, theme.ink)]
    if slide.layout == "two_columns":
        available = 7.1 - x if has_picture else full
        width = (available - .38) / 2
        font = 18 if has_picture else 21
        return [
            title,
            TextBox("left_body", _bullets(slide.body), box(x, 2.05, width, 4.7), font, theme.ink),
            TextBox("right_body", _bullets(slide.right_body), box(x + width + .38, 2.05, width, 4.7), font, theme.ink),
        ]
    return [title, TextBox("body", _bullets(slide.body), box(x, 2.05, body_width, 4.7), 22, theme.ink)]


def chart_box(theme: Theme, has_picture: bool):
    return box(theme.edge, 2.8, 6.5 - theme.edge if has_picture else 13.33 - 2 * theme.edge, 4.05)


def artwork_box(slide: SlideSpec, theme: Theme):
    x = 7.45 if slide.layout == "two_columns" else 6.9
    top = 2.8 if slide.layout == "column_chart" else 2.02
    return box(x, top, 13.33 - x - theme.edge, 6.33 - top)


def credit_box(slide: SlideSpec, theme: Theme):
    x, _, width, _ = artwork_box(slide, theme)
    return (x, Inches(6.43), width, Inches(.58))
