"""Build a source-grounded outline and deck without an online model."""

import re

from ppt_agent.planner import PlanningError
from ppt_agent.schemas import Brief, DeckSpec, Outline, OutlineItem, SlideSpec, SourceRef


class LocalPlanner:
    """Use excerpts of the chosen documents as editable slide content."""

    def ask(self, step, instructions, context, schema):
        if step == "outline":
            return self._outline(Brief.model_validate(context["brief"]), context["sources"])
        if step == "deck":
            return self._deck(Outline.model_validate(context["outline"]), context["sources"])
        raise PlanningError("本地改稿支持字号调整、图片和图表缩放、明确的文字替换。可通过「更新图表数据…」载入 CSV。")

    @staticmethod
    def _outline(brief, sources):
        excerpts = {}
        for material in sources:
            for line in material["lines"]:
                text = line["text"].strip()
                if not text or re.fullmatch(r"\[(?:PDF|原 PPT) 第 \d+ 页\]", text):
                    continue
                for clause in re.split(r"(?<=[。！？；!?])|(?<=\.)\s+", text):
                    clean = clause.strip()
                    if clean:
                        excerpt = clean if len(clean) <= 170 else clean[:169].rstrip() + "…"
                        excerpts[excerpt] = None
        evidence_pages = brief.slide_count - 2
        candidates = list(excerpts)
        if not candidates:
            raise PlanningError("材料中没有可提取的内容。请选择含文字的文档，或在在线模式识别图片。")
        if len(candidates) > evidence_pages:
            selected = [candidates[round(i * (len(candidates) - 1) / (evidence_pages - 1))]
                        for i in range(evidence_pages)]
        else:
            selected = candidates
        slides = [OutlineItem(title=brief.topic, message=f"面向 {brief.audience} · {brief.minutes} 分钟")]
        for index, excerpt in enumerate(selected, 1):
            title = excerpt[:25].rstrip("。！？；.!?")
            title = title if len(excerpt) <= 25 else title + "…"
            slides.append(OutlineItem(title=title or f"摘录 {index}", message=excerpt))
        for index in range(evidence_pages - len(selected)):
            slides.append(OutlineItem(title=f"待补充内容 {index + 1}", message="当前材料篇幅有限，请补充信息。"))
        materials = "、".join(item["material_id"] for item in sources)
        materials = materials if len(materials) <= 160 else materials[:159] + "…"
        slides.append(OutlineItem(title="材料回顾", message=f"材料已选用：{materials}"))
        missing = ["材料篇幅不足，保留待补充页面。"] if len(selected) < evidence_pages else []
        return Outline(slides=slides, missing=missing)

    @staticmethod
    def _deck(outline, sources):
        slides = []
        for index, page in enumerate(outline.slides):
            evidence = []
            if 0 < index < len(outline.slides) - 1 and not page.title.startswith("待补充内容 "):
                excerpt = page.message.removesuffix("…")
                evidence = [
                    SourceRef(material_id=material["material_id"], sha256=material["sha256"],
                              first_line=line["line"], last_line=line["line"])
                    for material in sources for line in material["lines"] if excerpt in line["text"]
                ][:1]
            slides.append(SlideSpec(layout="cover" if index == 0 else "bullets",
                                    title=page.title, body=[page.message], evidence=evidence))
        return DeckSpec(slides=slides)
