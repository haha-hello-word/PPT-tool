"""Choose a page budget before confirming the outline."""

from dataclasses import dataclass
from math import ceil
import re

from ppt_agent.schemas import OutlineItem


@dataclass(frozen=True)
class Pacing:
    pages: int
    minutes: int
    max_points: int
    point_chars: int


def pacing_for(brief, sources, *, pages=None):
    if pages is None:
        pages = brief.slide_count
    if pages is None:
        lines = {line.strip() for source in sources.values() for line in source.text[:18000].splitlines()
                 if line.strip() and not line.startswith(("#", "[原 PPT", "[PDF", "用户提供图片"))}
        units = sum(max(1, len(re.split(r"[。；！？.!?]", line.rstrip("。；！？.!?")))) for line in lines)
        capacity = max(4, min(units + 2, 2 + ceil(sum(map(len, lines)) / 85)))
        pages = max(4, min(20, capacity, 2 + ceil(brief.minutes * .95)))
    seconds = brief.minutes * 60 / pages
    return Pacing(pages, brief.minutes, max(2, min(5, int(seconds / 13))),
                  max(26, min(85, round(28 + seconds * .72))))


def shorten(text, limit):
    text = " ".join(text.split())
    if len(text) <= limit:
        return text
    head = text[:limit - 1].rstrip()
    boundaries = [head.rfind(mark) for mark in "。；，、. ,;！？」"]
    end = max(boundaries, default=-1)
    return (head[:end] if end >= limit * .65 else head).rstrip() + "…"


def fit_outline(outline, pacing, *, adjust_pages):
    cover, *body, closing = outline.slides
    desired = pacing.pages - 2
    if adjust_pages and len(body) > desired:
        merged = []
        for i in range(desired):
            chunk = body[i * len(body) // desired:(i + 1) * len(body) // desired]
            first = chunk[0]
            points = [point for page in chunk for point in (page.points or [page.message])]
            merged.append(OutlineItem(title=first.title, message=first.message, points=points[:6]))
        body = merged
    if adjust_pages:
        while len(body) < desired:
            index = max(range(len(body)), key=lambda i: len(body[i].points))
            page = body[index]
            if len(page.points) < 2:
                break
            cut = ceil(len(page.points) / 2)
            left, right = page.points[:cut], page.points[cut:]
            body[index:index + 1] = [page.model_copy(update={"points": left}),
                                     OutlineItem(title=shorten(right[0], 28), message=right[0], points=right)]
    adjusted = [cover]
    for slide in [*body, closing]:
        points = list(dict.fromkeys(shorten(point, pacing.point_chars) for point in slide.points))
        adjusted.append(slide.model_copy(update={"message": shorten(slide.message, pacing.point_chars),
                                               "points": points[:pacing.max_points]}))
    return outline.model_copy(update={"slides": adjusted})


def add_template_structure(outline, *, agenda, dividers):
    if not agenda and not dividers:
        return outline
    cover, *body, closing = outline.slides
    boundaries = [i * len(body) // max(1, dividers) for i in range(dividers)]
    titles = [shorten(body[i].title, 22) for i in boundaries]
    slides = [cover]
    if agenda:
        topics = titles or [shorten(body[i].title, 22) for i in sorted({j * len(body) // 4 for j in range(4)})]
        slides.append(OutlineItem(title="目录", message="本次汇报的主要环节", points=topics, template_role="agenda"))
    for i, page in enumerate(body):
        if i in boundaries:
            index = boundaries.index(i)
            slides.append(OutlineItem(title=titles[index], message=titles[index],
                                      points=[f"{index + 1:02d}"], template_role="divider"))
        slides.append(page)
    return outline.model_copy(update={"slides": [*slides, closing]})
