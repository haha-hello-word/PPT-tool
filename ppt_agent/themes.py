"""Theme profiles shared by native PPTX generation and preview."""

from dataclasses import dataclass
from typing import Literal

ThemeName = Literal["course", "technology", "academic", "green", "business"]
RGB = tuple[int, int, int]


@dataclass(frozen=True)
class Theme:
    label: str
    background: RGB
    ink: RGB
    accent: RGB
    cover_ink: RGB
    edge: float
    cover_y: float


THEMES: dict[ThemeName, Theme] = {
    "course": Theme("简洁课程", (247, 249, 253), (23, 40, 64), (32, 103, 173), (23, 40, 64), .80, 1.65),
    "technology": Theme("蓝色科技", (231, 241, 253), (18, 44, 76), (23, 101, 187), (13, 61, 116), .90, 1.38),
    "academic": Theme("学术答辩", (250, 244, 233), (56, 42, 48), (127, 52, 77), (101, 34, 53), 1.05, 1.60),
    "green": Theme("绿色低碳", (232, 247, 235), (27, 61, 44), (28, 127, 80), (25, 91, 60), .92, 1.48),
    "business": Theme("商务汇报", (237, 242, 247), (28, 50, 63), (17, 109, 116), (29, 68, 86), .85, 1.64),
}

KEYWORDS = {
    "green": ("节能", "减排", "绿色", "低碳", "环保", "生态", "碳中和", "可持续", "新能源", "renewable"),
    "technology": ("科技", "人工智能", "机器学习", "智能", "数字化", "算法", "Python", "AI", "软件", "工程"),
    "academic": ("论文", "答辩", "研究", "实验", "学术", "文献", "课题"),
    "business": ("商业", "市场", "销售", "融资", "财务", "经营", "产品路线图", "业务"),
}


def recommend_theme(topic: str, keyword: str = "") -> ThemeName:
    for value in (keyword, topic):
        folded = value.casefold()
        scores = {name: sum(word.casefold() in folded for word in words) for name, words in KEYWORDS.items()}
        best = max(scores, key=scores.get)
        if scores[best]:
            return best
    return "course"
