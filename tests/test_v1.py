from io import BytesIO
from zipfile import ZipFile

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
import pytest

from ppt_agent import workflow
from ppt_agent.pacing import pacing_for
from ppt_agent.pptx_io import inspect_deck, inspect_template_cover
from ppt_agent.schemas import Brief, DeckSpec, Outline, OutlineItem, SlideSpec
from ppt_agent.sources import load_sources
from ppt_agent.template_profile import describe_template
from ppt_agent.templates import TemplateLibrary


def template_bytes():
    deck = Presentation()
    first = deck.slides.add_slide(deck.slide_layouts[6])
    first.background.fill.solid()
    first.background.fill.fore_color.rgb = RGBColor(30, 58, 47)
    text = first.shapes.add_textbox(Inches(2), Inches(1), Inches(6), Inches(1.2))
    title = text.text_frame.paragraphs[0].add_run()
    title.text = "待替换的样例标题"
    title.font.color.rgb = RGBColor(222, 240, 160)
    title.font.size = Pt(29)
    raw = BytesIO()
    deck.save(raw)
    return raw.getvalue()


def test_import_zip_style_previews_and_digest_checks(tmp_path):
    raw = template_bytes()
    source = tmp_path / "模板样例.zip"
    with ZipFile(source, "w") as archive:
        archive.writestr("校园/开学.pptx", raw)
        archive.writestr("忽略.txt", "不作为模板导入")
    library = TemplateLibrary(tmp_path / "library")
    entries, errors = library.import_archive(source)
    assert not errors and len(entries) == 1
    entry = entries[0]
    assert library.search("", style="卡通校园") == [entry]
    assert not library.search("", style="科技产品")
    quoted = library.read(entry)
    assert quoted == raw and inspect_template_cover(quoted).slides[0].background == (30, 58, 47)
    assert describe_template(quoted, entry.name, style=entry.style).accent == (222, 240, 160)


@pytest.mark.parametrize("minutes, model_pages", [(2, 10), (10, 4)])
def test_template_style_in_both_model_steps_and_page_adjustment(tmp_path, minutes, model_pages):
    raw = template_bytes()
    profile = describe_template(raw, "课堂设计", style="卡通校园")
    material = tmp_path / "notes.md"
    material.write_text("\n".join(f"步骤 {i}：检查数据来源和用户的具体输入字段是否一致。" for i in range(60)),
                        encoding="utf-8")
    sources = load_sources([material])
    brief = Brief(topic="性能测试", audience="同学", minutes=minutes)
    seen = []

    class Model:
        def ask(self, step, instructions, context, schema):
            seen.append(step)
            assert context["template_style"]["style"] == "卡通校园"
            assert context["template_style"]["accent"] == (222, 240, 160)
            if step == "outline":
                assert schema is Outline
                return Outline(slides=[OutlineItem(title="性能测试", message="课程项目"), *[
                    OutlineItem(title=f"步骤 {i}", message="验证材料", points=[f"输入条件 {i}-{j}" for j in range(6)])
                    for i in range(model_pages - 2)
                ], OutlineItem(title="课堂小结", message="检查候选稿")])
            assert schema is DeckSpec
            slides = context["outline"]["slides"]
            return DeckSpec(slides=[SlideSpec(layout="cover" if i == 0 else "bullets", title=page["title"],
                                             body=page.get("points", [page["message"]]))
                                    for i, page in enumerate(slides)])

    model = Model()
    outline = workflow.plan_outline(model, brief, sources, template_profile=profile)
    budget = pacing_for(brief, sources)
    assert len(outline.slides) == budget.pages
    assert all(len(page.points) <= budget.max_points for page in outline.slides)
    assert outline.slides[0].title == "性能测试" and outline.slides[-1].title == "课堂小结"
    final = tmp_path / "export.pptx"
    workflow.generate_from_outline(model, outline, sources, final, font_path=None, template=raw,
                                   template_profile=profile, brief=brief)
    snapshot = inspect_deck(final)
    assert len(snapshot.slides) == budget.pages and seen == ["outline", "deck"]
    assert all(slide.background == profile.background for slide in snapshot.slides)
    assert not any("待替换的样例标题" in (shape.text or "") for slide in snapshot.slides for shape in slide.shapes)
    original_position = inspect_template_cover(raw).slides[0].shapes[0].bounds_emu
    assert snapshot.slides[0].shapes[0].bounds_emu == original_position
