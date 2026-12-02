"""Curated pilot templates and their display metadata."""

from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
PILOT_LIBRARY = PROJECT_ROOT / "PPT模板库"
PILOT_OUTPUT = PROJECT_ROOT / "output" / "template_pilot"

PILOT_TEMPLATES = {
    "#002 蓝粉色插画风大学生职业规划演示文稿.pptx": ("大学生职业规划", "蓝粉色插画风 · 大学生职业规划"),
    "#008 简约风职业规划演示文稿.pptx": ("大学生职业规划", "紫色简约风 · 大学生职业规划"),
    "#023 熊二俺想当学习委员PPT模板.pptx": ("校园班干部竞选", "熊二竞选学习委员"),
    "#024 熊二竞选班长PPT模板.pptx": ("校园班干部竞选", "熊二竞选班长"),
    "【朱红】中国风水墨模板.pptx": ("中国风与传统文化", "朱红 · 中国风水墨"),
    "【深棕】古风古韵模板.pptx": ("中国风与传统文化", "深棕 · 古风古韵"),
    "小庆资源库01.pptx": ("求职与岗位竞聘", "岗位竞聘与述职"),
    "小庆资源库16.pptx": ("求职与岗位竞聘", "自我介绍与岗位胜任力"),
    "治愈系 (4).pptx": ("治愈系插画", "千与千寻主题"),
    "治愈系 (6).pptx": ("治愈系插画", "晚安动物插画"),
}
CATEGORIES = tuple(dict.fromkeys(category for category, _ in PILOT_TEMPLATES.values()))
UNCATEGORIZED = "未分类"
