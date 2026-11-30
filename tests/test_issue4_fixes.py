"""Regression tests for native template artwork and font-independent previews."""

from io import BytesIO

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Inches, Pt

from ppt_agent.pptx_io import build_deck, inspect_deck
from ppt_agent.qa import check_generation, make_preview
from ppt_agent.schemas import DeckSpec, SlideSpec
from ppt_agent.template_design import ART_PREFIX


def png(color):
    image = Image.new("RGB", (40, 32), color)
    output = BytesIO()
    image.save(output, "PNG")
    output.seek(0)
    return output


def test_template_reuses_slide_artwork_and_text_slots_without_leaking_sample_text(tmp_path):
    original = Presentation()
    first = original.slides.add_slide(original.slide_layouts[6])
    _, rel = first.part.get_or_add_image_part(png((10, 37, 91)))
    bg = parse_xml(f"""<p:bg {nsdecls('p', 'a', 'r')}><p:bgPr>
        <a:blipFill><a:blip r:embed="{rel}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>
        <a:effectLst/></p:bgPr></p:bg>""")
    first.element.cSld.insert(0, bg)
    first.shapes.add_picture(png((200, 29, 64)), Inches(7), Inches(5), Inches(2), Inches(1.5))
    group = first.shapes.add_group_shape()
    shape = group.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(7), Inches(1), Inches(1), Inches(1))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(30, 200, 90)
    shape.text = "清除分组中的占位文字"

    def textbox(slide, text, x, y, width, height, points):
        box = slide.shapes.add_textbox(*(Inches(value) for value in (x, y, width, height)))
        run = box.text_frame.paragraphs[0].add_run()
        run.text = text
        run.font.size = Pt(points)
        run.font.color.rgb = RGBColor(255, 232, 198)
        return box

    cover_title = textbox(first, "清除样例标题", 1, .7, 5, 1.2, 31)
    textbox(first, "清除样例副标题", 1, 3, 5, 1, 19)
    content = original.slides.add_slide(original.slide_layouts[6])
    content.background.fill.solid()
    content.background.fill.fore_color.rgb = RGBColor(24, 67, 91)
    content.shapes.add_picture(png((79, 13, 164)), 0, 0, original.slide_width, original.slide_height)
    textbox(content, "清除内容页标题", .8, 1, 5, 1, 25)
    textbox(content, "清除内容页正文", .8, 3, 5, 2, 16)

    template = BytesIO()
    original.save(template)
    spec = DeckSpec(slides=[
        SlideSpec(layout="cover", title="生成标题", body=["生成副标题"]),
        *[SlideSpec(layout="bullets", title=f"第 {page} 页", body=["这是新内容"]) for page in range(2, 5)],
    ])
    output = build_deck(spec, {}, tmp_path / "candidate.pptx", template=template.getvalue(), font_name=None)
    candidate = Presentation(output)
    snapshot = inspect_deck(output)
    check_generation(snapshot, None, 0)
    assert len(candidate.slides) == 4
    for page in candidate.slides:
        assert len(page.element.xpath("./p:clrMapOvr")) == 1
        assert "清除" not in page.element.xml
        names = [shape.name for shape in page.shapes]
        assert any(name.startswith(ART_PREFIX) for name in names)
        assert names.index("title") > next(i for i, name in enumerate(names) if name.startswith(ART_PREFIX))

    cover = snapshot.slides[0]
    title = next(shape for shape in cover.shapes if shape.name == "title")
    assert title.bounds_emu == (cover_title.left, cover_title.top, cover_title.width, cover_title.height)
    assert title.text == "生成标题" and title.font_size_pt == 31
    assert title.color == (255, 232, 198)
    assert cover._background_image
    preview, _ = make_preview(snapshot, cover.slide_id, None)
    assert preview.getpixel((20, 20)) == (10, 37, 91)
    assert preview.getpixel((950, 700)) == (200, 29, 64)
    assert preview.getpixel((950, 180)) == (30, 200, 90)
    second, _ = make_preview(snapshot, snapshot.slides[1].slide_id, None)
    assert second.getpixel((100, 100)) == (79, 13, 164)
