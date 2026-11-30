from pathlib import Path
from zipfile import ZipFile

from pptx import Presentation
from pptx.util import Inches, Pt
import pytest

from ppt_agent import workflow
from ppt_agent.pptx_io import inspect_deck
from ppt_agent.schemas import EditScope, ObjectRef


class UnusedPlanner:
    def ask(self, *args):
        pytest.fail("字号修改应直接执行")


@pytest.mark.parametrize("generated", [False, True])
def test_resize_selected_runs_and_preserve_native_formatting(tmp_path, generated):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = "Inherited title"
    layout_title = deck.slide_layouts[5].placeholders.get(idx=0)
    layout_title.text_frame.paragraphs[0].font.size = Pt(5)
    body = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(7), Inches(1))
    paragraph = body.text_frame.paragraphs[0]
    paragraph.font.size = Pt(4)
    paragraph.add_run().text = "中文"
    emphasis = paragraph.add_run()
    emphasis.text = " with emphasis"
    emphasis.font.size = Pt(6)
    emphasis.font.bold = True
    emphasis.font.name = "Arial"
    slide.shapes.add_textbox(Inches(1), Inches(4), Inches(6), Inches(1)).text = "Unselected"
    source = tmp_path / "source.pptx"
    deck.save(source)
    store = workflow.initialize(tmp_path / "project", source, generated=generated)
    active, _ = store.active()
    page = inspect_deck(active.path).slides[0]
    assert [shape.run_font_sizes for shape in page.shapes[:2]] == [[500], [400, 600]]
    allowed = [
        EditScope(target=ObjectRef(slide_id=page.slide_id, shape_id=shape.shape_id), fields={"run_font_sizes"})
        for shape in page.shapes[:2]
    ]

    run, report = workflow.propose_edit(store, UnusedPlanner(), "将文字放大500%", allowed, {})
    assert {change.field for change in report.changes} == {"run_font_sizes"}
    assert report.changed_parts == ["ppt/slides/slide1.xml"]
    assert store.active()[0] == active
    revised = store.confirm(run)
    result = inspect_deck(revised.path).slides[0]
    assert [shape.run_font_sizes for shape in result.shapes[:2]] == [[3000], [2400, 3600]]
    assert result.shapes[2] == page.shapes[2]
    assert [shape.bounds_emu for shape in result.shapes] == [shape.bounds_emu for shape in page.shapes]
    assert [shape.text for shape in result.shapes] == [shape.text for shape in page.shapes]
    native = Presentation(revised.path).slides[0].shapes[1].text_frame.paragraphs[0].runs[1]
    assert native.font.bold and native.font.name == "Arial"
    with ZipFile(active.path) as before, ZipFile(revised.path) as after:
        assert all(before.read(name) == after.read(name) for name in before.namelist() if name not in report.changed_parts)
    assert store.checkout() == active


def test_size_overflow_remains_reviewable(tmp_path):
    font = Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc")
    if not font.is_file():
        pytest.skip("Linux 测试字体不可用")
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    body = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(.22))
    paragraph = body.text_frame.paragraphs[0]
    paragraph.text = "示例文字"
    paragraph.font.size = Pt(6)
    source = tmp_path / "source.pptx"
    deck.save(source)
    store = workflow.initialize(tmp_path / "project", source, generated=False)
    active, _ = store.active()
    page = inspect_deck(active.path).slides[0]
    allowed = [EditScope(target=ObjectRef(slide_id=page.slide_id, shape_id=body.shape_id), fields={"run_font_sizes"})]

    run, report = workflow.propose_edit(store, UnusedPlanner(), "将文字放大到500%", allowed, {},
                                        font_path=font, font_index=2)
    assert report.changes[0].after == [3000]
    assert any("可能溢出" in warning for warning in report.unverified)
    assert store.active()[0] == active
    assert inspect_deck(store.confirm(run).path).slides[0].shapes[0].run_font_sizes == [3000]
