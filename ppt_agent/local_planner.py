"""Build a source-grounded outline and deck without an online model."""

import re

from ppt_agent.planner import PlanningError
from ppt_agent.schemas import Brief, DeckSpec, Outline, OutlineItem, SlideSpec, SourceRef


def _short(text, limit):
    return text if len(text) <= limit else text[:limit - 1].rstrip() + "…"


class LocalPlanner:
    """Use excerpts of the chosen documents as editable slide content."""

    def ask(self, step, instructions, context, schema):
        if step == "outline":
            return self._outline(Brief.model_validate(context["brief"]), context["sources"], context.get("relevant_evidence", []))
        if step == "deck":
            return self._deck(Outline.model_validate(context["outline"]), context["sources"], context.get("presentation_examples", []))
        raise PlanningError("本地改稿支持字号调整、图片移动、图片和图表缩放、明确的文字替换。可通过「更新图表数据…」载入 CSV。")

    @staticmethod
    def _outline(brief, sources, evidence):
        sections, network, seen = [], [], set()
        ranked = {(line['material_id'], line['line']): len(evidence) - i for i, line in enumerate(evidence)}
        for material in sources:
            lines = material["lines"]
            if material.get("source_url"):
                if len(lines) >= 2:
                    network.append((lines[0]["text"], [_short(lines[1]["text"], 140)], 0))
                continue
            heading, points, relevance = "", [], 0
            for line in lines:
                text = line["text"].strip()
                if not text or re.fullmatch(r"[| :\-]+", text):
                    continue
                if re.match(r"^#{1,6}\s+", text) or re.fullmatch(r"\[(?:PDF|原 PPT) 第 \d+ 页\]", text):
                    if points:
                        sections.append((heading, points, relevance))
                    heading = re.sub(r"^#{1,6}\s+", "", text) if text.startswith("#") else ""
                    points, relevance = [], 0
                    continue
                text = re.sub(r"^(?:[-*•]\s+|\d+[.)、]\s*)", "", text)
                for clause in re.split(r"(?<=[。！？；!?])|(?<=\.)\s+", text):
                    clean = clause.strip()
                    if not clean or clean in seen:
                        continue
                    seen.add(clean)
                    if len(points) == 3:
                        sections.append((heading, points, relevance))
                        points, relevance = [], 0
                    points.append(_short(clean, 116))
                    relevance += ranked.get((material["material_id"], line["line"]), 0)
            if points:
                sections.append((heading, points, relevance))
        evidence_pages = brief.slide_count - 2
        if not sections and not network:
            raise PlanningError("材料中没有可提取的内容。请选择含文字的文档，或在在线模式识别图片。")
        while len(sections) < evidence_pages:
            longest = max(range(len(sections)), key=lambda i: len(sections[i][1]), default=None)
            if longest is None or len(sections[longest][1]) < 2:
                break
            heading, points, score = sections[longest]
            cut = (len(points) + 1) // 2
            sections[longest:longest + 1] = [(heading, points[:cut], score), (heading, points[cut:], score)]
        indices = sorted(sorted(range(len(sections)), key=lambda i: -sections[i][2])[:evidence_pages])
        selected = [sections[i] for i in indices] + network[:max(0, evidence_pages - len(indices))]
        slides = [OutlineItem(title=brief.topic, message=f"面向 {brief.audience} · {brief.minutes} 分钟")]
        titles = set()
        for index, (heading, points, _) in enumerate(selected, 1):
            title = _short((heading or points[0]).rstrip("。！？；.!?"), 28) or f"要点 {index}"
            if title in titles:
                title = _short(points[0].rstrip("。！？；.!?"), 28)
            titles.add(title)
            slides.append(OutlineItem(title=title, message=points[0], points=points))
        for index in range(evidence_pages - len(selected)):
            slides.append(OutlineItem(title=f"待补充内容 {index + 1}", message="当前材料篇幅有限，请补充信息。"))
        recap = [_short(title, 50) for title in (page.title for page in slides[1:1 + len(selected)])][:4]
        slides.append(OutlineItem(title="要点回顾", message="回顾前面各页主题。", points=recap))
        missing = ["材料篇幅不足，保留待补充页面。"] if len(selected) < evidence_pages else []
        return Outline(slides=slides, missing=missing)

    @staticmethod
    def _deck(outline, sources, examples):
        slides = []
        for index, page in enumerate(outline.slides):
            evidence = []
            points = page.points or [page.message]
            if 0 < index < len(outline.slides) - 1:
                for point in points:
                    excerpt = point.removesuffix("…")
                    match = next(((material, line) for material in sources for line in material["lines"]
                                  if excerpt in line["text"]), None)
                    if match:
                        material, line = match
                        reference = SourceRef(material_id=material["material_id"], sha256=material["sha256"],
                                              first_line=line["line"], last_line=line["line"])
                        if reference not in evidence:
                            evidence.append(reference)
            comparison = bool(examples and re.search(r"比较|对比|优缺点|\bvs\.?\b|comparison", page.title, re.I))
            columns = 0 < index < len(outline.slides) - 1 and (len(points) >= 4 or (comparison and len(points) >= 2))
            split = (len(points) + 1) // 2 if columns else len(points)
            slides.append(SlideSpec(layout="cover" if index == 0 else "two_columns" if columns else "bullets",
                                    title=page.title, body=points[:split], right_body=points[split:], evidence=evidence))
        return DeckSpec(slides=slides)
