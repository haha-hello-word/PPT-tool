"""Layout components for the fixed course theme."""

from dataclasses import dataclass

from pptx.util import Inches

from ppt_agent.schemas import SlideSpec

WIDTH = 12_192_000
HEIGHT = 6_858_000
FONT_NAME = "Noto Sans CJK SC"
BACKGROUND = (247, 249, 253)


@dataclass(frozen=True)
class TextBox:
    name: str
    text: str
    position: tuple[int, int, int, int]
    font_size: int
    color: tuple[int, int, int] = (23, 40, 64)


def box(x: float, y: float, width: float, height: float) -> tuple[int, int, int, int]:
    return Inches(x), Inches(y), Inches(width), Inches(height)


def _bullets(items: list[str]) -> str:
    return "\n".join(f"•  {item}" for item in items)


def text_boxes(slide: SlideSpec) -> list[TextBox]:
    if slide.layout == "cover":
        return [
            TextBox("title", slide.title, box(0.9, 1.65, 11.5, 2.05), 44),
            TextBox("body", "\n".join(slide.body), box(0.95, 4.1, 11.4, 2.55), 20),
        ]

    title = TextBox("title", slide.title, box(0.8, 0.5, 11.7, 1.25), 30)
    if slide.layout == "column_chart":
        return [
            title,
            TextBox("body", "\n".join(slide.body), box(0.85, 1.82, 11.6, 0.85), 18),
        ]
    if slide.layout == "two_columns":
        return [
            title,
            TextBox("left_body", _bullets(slide.body), box(0.85, 2.05, 5.4, 4.7), 21),
            TextBox("right_body", _bullets(slide.right_body), box(6.95, 2.05, 5.4, 4.7), 21),
        ]
    return [title, TextBox("body", _bullets(slide.body), box(0.85, 2.05, 11.6, 4.7), 23)]


CHART_BOX = box(0.85, 2.8, 11.6, 4.05)
