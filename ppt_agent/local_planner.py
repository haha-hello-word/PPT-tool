"""Build a source-grounded outline and deck without an online model."""

import re

from ppt_agent.planner import PlanningError
from ppt_agent.schemas import Brief, ChartBinding, DeckSpec, Outline, OutlineItem, SlideSpec, SourceRef


def _short(text, limit):
    return text if len(text) <= limit else text[:limit - 1].rstrip() + "…"


NUMBERED_HEADING = re.compile(r"^#{1,6}\s*第\s*\d+\s*页\s*[·|｜:：—–-]?\s*(.+)")


def _plain_point(line):
    return re.sub(r"^(?:[-*•]\s+|\d+[.)、]\s*)", "", line).replace("**", "").strip()


def _numbered_outline(brief, sources):
    local = [material for material in sources if not material.get("source_url")]
    if len(local) != 1:
        return None
    blocks = []
    for entry in local[0]["lines"]:
        line = entry["text"].strip()
        if match := NUMBERED_HEADING.match(line):
            blocks.append((match[1].strip(), []))
        elif blocks and line:
            blocks[-1][1].append(_plain_point(line))
    if len(blocks) < 3:
        return None
    cover, body, closing = None, [], None
    for heading, lines in blocks:
        if re.fullmatch(r"封面|首页", heading):
            cover = next((line.partition("：")[2] for line in lines if line.startswith("副标题：")), None)
            continue
        if re.search(r"(?:封底|收尾|致谢|结束|结语|结尾|尾页|行动号召)", heading):
            closing = heading
            continue
        draft = [line for line in lines if line and not re.fullmatch(r"[-| :]+", line) and not re.match(
            r"^(?:页面标题|核心内容|视觉建议|讲述提示|落款)[：:(（]", line)]
        qualifiers = [line.partition("：")[0] for line in lines if line.startswith("核心内容（") and "假设" in line]
        if qualifiers and draft:
            draft[0] = "示例假设 · " + draft[0]
        if draft:
            body.append(OutlineItem(title=_short(heading, 28), message=draft[0], points=[_short(point, 116) for point in draft[:5]]))
    count = brief.slide_count - 2
    if len(body) < count:
        return None
    keep = [body[round(i * (len(body) - 1) / max(1, count - 1))] for i in range(count)]
    slides = [OutlineItem(title=brief.topic, message=cover or f"面向 {brief.audience} · {brief.minutes} 分钟"), *keep,
              OutlineItem(title=closing or "要点回顾", message="回顾前面各页主题。", points=[page.title for page in keep[:4]])]
    return Outline(slides=slides)


class LocalPlanner:
    """Use excerpts of the chosen documents as editable slide content."""

    def ask(self, step, instructions, context, schema):
        if step == "outline":
            brief = Brief.model_validate(context["brief"])
            if context.get("template_style") and (sectioned := _numbered_outline(brief, context["sources"])):
                return sectioned
            return self._outline(brief, context["sources"], context.get("relevant_evidence", []),
                                 context.get("template_style", {}).get("style"))
        if step == "deck":
            return self._deck(Outline.model_validate(context["outline"]), context["sources"],
                              context.get("presentation_examples", []), context.get("public_data_tables", {}))
        raise PlanningError("本地改稿支持字号调整、图片移动、图片和图表缩放、明确的文字替换。可通过「更新图表数据…」载入 CSV。")

    @staticmethod
    def _outline(brief, sources, evidence, style=None):
        sections, network, seen = [], [], set()
        ranked = {(line['material_id'], line['line']): len(evidence) - i for i, line in enumerate(evidence)}
        for material in sources:
            lines = material["lines"]
            if material.get("source_url"):
                if len(lines) >= 2 and material.get("format") != ".csv":
                    network.append((lines[0]["text"], [_short(lines[1]["text"], 140)], 0))
                continue
            heading, points, relevance = "", [], 0
            for line in lines:
                text = line["text"].strip()
                if not text or re.fullmatch(r"[| :\-]+", text):
                    continue
                if re.match(r"^\*{0,2}(?:视觉建议|讲述提示)\*{0,2}\s*[：:]", text):
                    continue
                if re.match(r"^#{1,6}\s+", text) or re.fullmatch(r"\[(?:PDF|原 PPT) 第 \d+ 页\]", text):
                    if points:
                        sections.append((heading, points, relevance))
                    heading = re.sub(r"^#{1,6}\s+", "", text) if text.startswith("#") else ""
                    heading = re.sub(r"^第\s*\d+\s*页\s*[·|｜:：—–-]?\s*", "", heading)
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
        ending = {"卡通校园": "课堂小结", "人物演讲": "结语", "学术答辩": "结论与回顾",
                  "商务汇报": "总结与后续", "科技产品": "方案回顾"}.get(style, "要点回顾")
        slides.append(OutlineItem(title=ending, message="回顾前面各页主题。", points=recap))
        missing = ["材料篇幅不足，保留待补充页面。"] if len(selected) < evidence_pages else []
        return Outline(slides=slides, missing=missing)

    @staticmethod
    def _deck(outline, sources, examples, public_tables):
        slides = []
        source_urls = {material["material_id"]: material.get("source_url") for material in sources}
        used_charts = set()
        for index, page in enumerate(outline.slides):
            evidence = []
            points = page.points or [page.message]
            if 0 < index < len(outline.slides) - 1:
                for point in points:
                    excerpt = point.removesuffix("…").removeprefix("示例假设 · ").rstrip()
                    match = next(((material, line) for material in sources for line in material["lines"]
                                  if excerpt in line["text"] or excerpt in _plain_point(line["text"])), None)
                    if match:
                        material, line = match
                        reference = SourceRef(material_id=material["material_id"], sha256=material["sha256"],
                                              first_line=line["line"], last_line=line["line"])
                        if reference not in evidence:
                            evidence.append(reference)
            dataset = next((url for ref in evidence if (url := source_urls[ref.material_id]) in public_tables
                            and url not in used_charts), None)
            if dataset:
                used_charts.add(dataset)
                slides.append(SlideSpec(layout="column_chart", title=page.title, body=points[:1], evidence=evidence,
                                        chart=ChartBinding.model_validate(public_tables[dataset])))
                continue
            comparison = bool(examples and re.search(r"比较|对比|优缺点|\bvs\.?\b|comparison", page.title, re.I))
            columns = 0 < index < len(outline.slides) - 1 and (len(points) >= 4 or (comparison and len(points) >= 2))
            split = (len(points) + 1) // 2 if columns else len(points)
            slides.append(SlideSpec(layout="cover" if index == 0 else "two_columns" if columns else "bullets",
                                    title=page.title, body=points[:split], right_body=points[split:], evidence=evidence))
        return DeckSpec(slides=slides)
