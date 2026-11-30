"""Regression coverage for scoped edits and opening independent replay or material files."""

from io import BytesIO
import json
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
import pytest

from ppt_agent import workflow
from ppt_agent.local_planner import LocalPlanner
from ppt_agent.planner import PlanningError, ReplayPlanner
from ppt_agent.pptx_io import inspect_deck
from ppt_agent.schemas import Brief, EditScope, GEOMETRY_FIELDS, ObjectRef
from ppt_agent.sources import load_sources
from ppt_agent.template_design import ART_PREFIX


FIXTURES = Path(__file__).resolve().parents[1] / "evals" / "fixtures"


class NoModel:
    def ask(self, *args):
        pytest.fail("明确的缩放或文字替换不应调用模型")


def picture_bytes():
    stream = BytesIO()
    Image.new("RGB", (100, 120), (15, 40, 90)).save(stream, "PNG")
    stream.seek(0)
    return stream


@pytest.mark.parametrize("generated", [True, False])
def test_resize_preserves_image_ratio_package_and_undo(tmp_path, generated):
    original = tmp_path / "版式.pptx"
    deck = Presentation()
    first = deck.slides.add_slide(deck.slide_layouts[6])
    height = deck.slide_height if generated else Inches(2)
    top = 0 if generated else Inches(1)
    photo = first.shapes.add_picture(picture_bytes(), Inches(7), top, width=Inches(3), height=height)
    photo.name = ART_PREFIX + "满高照片" if generated else "独立图片"
    box = first.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    box.text = "旧标题"
    second = deck.slides.add_slide(deck.slide_layouts[6])
    second.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text = "第 2 页不变"
    deck.save(original)
    store = workflow.initialize(tmp_path / "project", original, generated=generated)
    initial, _ = store.active()
    picture_target = ObjectRef(slide_id=first.slide_id, shape_id=photo.shape_id)
    scope = EditScope(target=picture_target, fields=set(GEOMETRY_FIELDS))
    wrong = EditScope(target=ObjectRef(slide_id=first.slide_id, shape_id=box.shape_id), fields={"text"})
    with pytest.raises(PlanningError, match="标有「图片」"):
        workflow.propose_edit(store, NoModel(), "将图片放大", [wrong], {})
    with pytest.raises(PlanningError, match="勾选"):
        workflow.propose_edit(store, NoModel(), "将图片放大", [EditScope(target=picture_target, fields={"text"})], {})

    run_id, report = workflow.propose_edit(store, NoModel(), "将图片放大２０％", [scope], {})
    assert store.active()[0] == initial
    assert report.changed_parts == ["ppt/slides/slide1.xml"]
    confirmed = store.confirm(run_id)
    old = inspect_deck(initial.path)
    new = inspect_deck(confirmed.path)
    src, dest = old.slides[0].shapes[0], new.slides[0].shapes[0]
    assert new.slides[1] == old.slides[1] and src.image_sha256 == dest.image_sha256
    assert dest.bounds_emu[2:] == tuple(round(value * 1.2) for value in src.bounds_emu[2:])
    assert dest.bounds_emu[1] < 0 if generated else dest.bounds_emu[1] >= 0
    with ZipFile(initial.path) as old_zip, ZipFile(confirmed.path) as new_zip:
        assert all(old_zip.read(name) == new_zip.read(name) for name in old_zip.namelist() if name not in report.changed_parts)
    assert store.checkout() == initial


def test_explicit_text_edit_supports_generated_placeholder(tmp_path):
    original = tmp_path / "placeholder.pptx"
    deck = Presentation()
    page = deck.slides.add_slide(deck.slide_layouts[0])
    title = page.shapes.title
    title.text = "小组汇报初稿"
    deck.save(original)
    store = workflow.initialize(tmp_path / "project", original, generated=True)
    scope = EditScope(target=ObjectRef(slide_id=page.slide_id, shape_id=title.shape_id), fields={"text"})
    run, _ = workflow.propose_edit(store, NoModel(), "将“初稿”改为“定稿”", [scope], {})
    assert inspect_deck(store.confirm(run).path).slides[0].shapes[0].text == "小组汇报定稿"


def test_local_docx_generation_keeps_material_facts(tmp_path):
    path = tmp_path / "校园调研.docx"
    doc = Document()
    doc.add_paragraph("走访覆盖两个年级。")
    doc.add_paragraph("共回收 42 份有效问卷。")
    table = doc.add_table(rows=1, cols=2)
    table.rows[0].cells[0].text = "参与对象"
    table.rows[0].cells[1].text = "学生志愿者"
    doc.save(path)
    sources = load_sources([path])
    planner = LocalPlanner()
    outline = workflow.plan_outline(planner, Brief(topic="校园调研", audience="同学", minutes=5, slide_count=6), sources)
    output = tmp_path / "document.pptx"
    spec = workflow.generate_from_outline(planner, outline, sources, output, font_path=None)
    slides = inspect_deck(output).slides
    assert len(slides) == 6 and "42 份有效问卷" in slides[2].shapes[1].text
    assert "学生志愿者" in slides[3].shapes[1].text
    assert outline.missing and spec.slides[2].evidence[0].material_id == path.stem


def test_replay_load_reports_type_json_location_and_response_errors(tmp_path):
    source = tmp_path / "回放.JSON"
    valid = json.loads((FIXTURES / "agent_replay.json").read_text(encoding="utf-8"))
    source.write_text(json.dumps(valid, ensure_ascii=False), encoding="utf-8-sig")
    assert ReplayPlanner.load(source).has_response("outline")
    source.write_text('{"outline":\n [}', encoding="utf-8")
    with pytest.raises(PlanningError, match="第 2 行"):
        ReplayPlanner.load(source)
    source.write_text('{"outline":[{"slides":[]}]}', encoding="utf-8")
    with pytest.raises(PlanningError, match="outline 第 1 条"):
        ReplayPlanner.load(source)
    with pytest.raises(PlanningError, match="选择材料"):
        ReplayPlanner.load(tmp_path / "问题.docx")
