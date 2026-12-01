from io import BytesIO

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches

from ppt_agent.local_planner import LocalPlanner
from ppt_agent.schemas import Brief
from ppt_agent.sources import load_sources
from ppt_agent.template_profile import describe_template
from ppt_agent.workflow import generate_from_outline, plan_outline


def test_imported_template_reuses_numbered_card_layout_and_preserves_page_budget(tmp_path):
    template = Presentation()
    blank = template.slide_layouts[6]
    cover = template.slides.add_slide(blank)
    cover.shapes.add_textbox(Inches(1), Inches(1), Inches(7), Inches(1)).text = "封面"
    agenda = template.slides.add_slide(blank)
    agenda.shapes.add_textbox(Inches(.8), Inches(.5), Inches(8), Inches(.7)).text = "目录"
    for index, (left, top) in enumerate(((.8, 2), (5, 2), (.8, 4)), 1):
        card = agenda.shapes.add_group_shape()
        panel = card.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, 0, 0, Inches(2.8), Inches(1))
        panel.fill.solid()
        panel.fill.fore_color.rgb = RGBColor.from_string("252934")
        card.shapes.add_textbox(Inches(.15), Inches(.2), Inches(.86), Inches(.55)).text = f"{index:02d}"
        card.shapes.add_textbox(Inches(1.05), Inches(.2), Inches(1.5), Inches(.55)).text = "样例章节内容"
        card.left = Inches(left)
        card.top = Inches(top)
        card.width = Inches(4)
    divider = template.slides.add_slide(blank)
    divider.shapes.add_textbox(Inches(.8), Inches(2), Inches(1.1), Inches(1)).text = "01"
    divider.shapes.add_textbox(Inches(2.4), Inches(2), Inches(6), Inches(1)).text = "样例章节标题"
    body = template.slides.add_slide(blank)
    body.shapes.add_textbox(Inches(.8), Inches(.5), Inches(8), Inches(.7)).text = "正文标题"
    body.shapes.add_textbox(Inches(.8), Inches(1.6), Inches(8), Inches(4)).text = "在此填写正文"
    raw = BytesIO()
    template.save(raw)
    profile = describe_template(raw.getvalue(), "任意本地模板")
    assert profile.page_map["agenda"] == (2,)
    assert profile.page_map["divider"] == (3,)

    material = tmp_path / "notes.md"
    material.write_text("\n\n".join(f"# 环节{i}\n活动情况记录{i}。" for i in range(1, 11)), encoding="utf-8")
    sources = load_sources([material])
    brief = Brief(topic="校园活动", audience="同学", minutes=10, slide_count=12)
    planner = LocalPlanner()
    outline = plan_outline(planner, brief, sources, template_profile=profile)
    assert len(outline.slides) == 12
    assert outline.slides[1].template_role == "agenda"
    assert [slide.points for slide in outline.slides if slide.template_role == "divider"] == [["01"], ["02"]]

    output = tmp_path / "generated.pptx"
    generate_from_outline(planner, outline, sources, output, font_path=None, template=raw.getvalue(),
                          template_profile=profile, brief=brief)
    generated = Presentation(output)
    agenda = generated.slides[1]
    assert sum(shape.shape_type == MSO_SHAPE_TYPE.GROUP for shape in agenda.shapes) == 2
    textboxes = {shape.name: shape for shape in agenda.shapes if shape.has_text_frame}
    assert textboxes["body_1"].text == outline.slides[1].points[0]
    assert abs(textboxes["body_1"].left - Inches(.8 + 4 * 1.05 / 2.8)) < Inches(.01)
    assert textboxes["agenda_number_2"].text == "02"
    assert "样例章节内容" not in agenda.element.xml
    assert any(slide.has_notes_slide and "notes.md" in slide.notes_slide.notes_text_frame.text
               for slide in generated.slides)
