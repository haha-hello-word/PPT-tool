from io import BytesIO
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt
import pytest

from ppt_agent import web_research, workflow
from ppt_agent.local_edits import picture_move
from ppt_agent.local_planner import LocalPlanner
from ppt_agent.pptx_io import build_deck, inspect_deck
from ppt_agent.restyle import restyle_deck
from ppt_agent.retrieval import rank_passages
from ppt_agent.schemas import Brief, ChartBinding, DeckSpec, EditScope, ObjectRef, SlideSpec
from ppt_agent.sources import load_sources, planning_context


def make_picture_deck(path):
    deck = Presentation()
    blank = deck.slide_layouts[6]
    slide = deck.slides.add_slide(blank)
    text = slide.shapes.add_textbox(Inches(.5), Inches(.5), Inches(3), Inches(.8))
    run = text.text_frame.paragraphs[0].add_run()
    run.text = "CPU 规格与功耗"
    run.font.size = Pt(3)
    image = BytesIO()
    Image.new("RGB", (120, 80), "#1c608a").save(image, format="PNG")
    image.seek(0)
    slide.shapes.add_picture(image, Inches(1), Inches(2), Inches(2), Inches(1.4))
    deck.slides.add_slide(blank)
    deck.save(path)


def test_nonsequential_slide_parts_support_large_and_absolute_font_edits(tmp_path):
    original = tmp_path / "original.pptx"
    make_picture_deck(original)
    source = tmp_path / "gapped.pptx"
    with ZipFile(original) as before, ZipFile(source, "w") as after:
        for name in before.namelist():
            data = before.read(name)
            if name in {"ppt/_rels/presentation.xml.rels", "[Content_Types].xml"}:
                data = data.replace(b"slides/slide1.xml", b"slides/slide37.xml")
            after.writestr(name.replace("/slide1.xml", "/slide37.xml"), data)

    store = workflow.initialize(tmp_path / "project", source, generated=True)
    base, _ = store.active()
    slide = inspect_deck(base.path).slides[0]
    target = ObjectRef(slide_id=slide.slide_id, shape_id=slide.shapes[0].shape_id)
    scope = [EditScope(target=target, fields={"run_font_sizes"})]
    run, report = workflow.propose_edit(store, LocalPlanner(), "将文字放大1000%", scope, {})
    assert report.changed_parts == ["ppt/slides/slide37.xml"]
    confirmed = store.confirm(run)
    assert inspect_deck(confirmed.path).slides[0].shapes[0].run_font_sizes == [3300]
    with ZipFile(base.path) as before, ZipFile(confirmed.path) as after:
        assert before.namelist() == after.namelist()
        assert all(before.read(name) == after.read(name) for name in before.namelist() if name not in report.changed_parts)
    run, _ = workflow.propose_edit(store, LocalPlanner(), "将字号设为32pt", scope, {})
    assert inspect_deck(store.confirm(run).path).slides[0].shapes[0].run_font_sizes == [3200]


def test_move_picture_command_then_amend_candidate(tmp_path):
    source = tmp_path / "source.pptx"
    make_picture_deck(source)
    store = workflow.initialize(tmp_path / "project", source, generated=False)
    base, _ = store.active()
    original = inspect_deck(base.path)
    page = original.slides[0]
    photo = page.shapes[1]
    target = ObjectRef(slide_id=page.slide_id, shape_id=photo.shape_id)
    scope = [EditScope(target=target, fields={"left", "top"})]
    initial_run, report = workflow.propose_edit(store, LocalPlanner(), "将图片移至右上角", scope, {})
    first, _ = store.pending_file(initial_run)
    shifted = inspect_deck(first).slides[0].shapes[1]
    assert {item.field for item in report.changes} == {"left", "top"}
    assert shifted.bounds_emu[0] > photo.bounds_emu[0] and shifted.bounds_emu[1] < photo.bounds_emu[1]
    move = picture_move(target, shifted, original, 0, original.height_emu)
    current_run = workflow.stage_picture_move(store, move, pending=initial_run)
    assert store.active()[0] == base
    with pytest.raises(ValueError, match="放弃"):
        store.confirm(initial_run)
    current = store.confirm(current_run)
    amended = inspect_deck(current.path).slides[0]
    assert amended.shapes[0] == page.shapes[0]
    result = amended.shapes[1]
    assert result.bounds_emu == (0, original.height_emu - photo.bounds_emu[3], *photo.bounds_emu[2:])
    assert result.image_sha256 == photo.image_sha256
    row = next(row for row in store.status()["candidates"] if row["id"] == current_run)
    assert row["patch"]["movements"][0]["op"] == "move_resize"
    assert next(item for item in row["report"]["changes"] if item["field"] == "left")["before"] == photo.bounds_emu[0]
    assert store.checkout() == base


def test_template_matches_roles_when_examples_are_out_of_order(tmp_path):
    template = Presentation()
    blank = template.slide_layouts[6]
    palette = [(235, 215, 215), (215, 235, 215), (220, 225, 240), (235, 235, 210)]
    chart_slide, closing, two, cover = [template.slides.add_slide(layout)
                                        for layout in (blank, blank, blank, template.slide_layouts[0])]
    for slide, color in zip(template.slides, palette, strict=True):
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor(*color)

    def box(slide, text, x, y, width):
        slide.shapes.add_textbox(Inches(x), Inches(y), Inches(width), Inches(.7)).text = text

    box(chart_slide, "图表标题", 1, .5, 5)
    data = CategoryChartData()
    data.categories = ["A", "B"]
    data.add_series("样例", [5, 7])
    chart_slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(6), Inches(3), data)
    box(closing, "总结", 1, .5, 5)
    box(two, "比较", 1, .5, 5)
    box(two, "左栏", 1, 2, 3)
    box(two, "右栏", 6, 2, 3)
    cover.shapes.title.text = "样例封面"
    raw = BytesIO()
    template.save(raw)
    csv = tmp_path / "comparison.csv"
    csv.write_text("型号,分值\nA,8\nB,9\n", encoding="utf-8")
    sources = load_sources([csv])
    spec = DeckSpec(slides=[
        SlideSpec(layout="cover", title="性能比较"),
        SlideSpec(layout="two_columns", title="对比要点", body=["左侧正文"], right_body=["右侧正文"]),
        SlideSpec(layout="column_chart", title="性能测试", chart=ChartBinding(material_id=csv.stem,
                  category_column="型号", value_column="分值", unit="性能")),
        SlideSpec(layout="bullets", title="总结", body=["保留结论"]),
    ])
    generated = build_deck(spec, sources, tmp_path / "generated.pptx", template=raw.getvalue())
    expected = [palette[i] for i in (3, 2, 0, 1)]
    assert [slide.background for slide in inspect_deck(generated).slides] == expected
    base = build_deck(spec, sources, tmp_path / "base.pptx")
    # Existing documents keep their objects; the chart on page 3 still picks template page 1.
    changed = tmp_path / "styled.pptx"
    restyle_deck(base, raw.getvalue(), changed)
    after = inspect_deck(changed)
    assert [slide.background for slide in after.slides[1:]] == expected[1:]
    assert after.slides[2].shapes[-1].chart_series.values == [8, 9]


@pytest.mark.parametrize("online", [False, True])
def test_web_evidence_and_native_notes_in_both_planners(monkeypatch, tmp_path, online):
    requested = []

    def search(host, query, namespace):
        requested.append((host, query))
        if namespace == 0:
            return [{"title": "中央处理器", "extract": "中央处理器负责执行指令。"}]
        return [{"title": "File:CPU presentation slides.pdf", "snippet": "<b>Slides</b>"}]

    monkeypatch.setattr(web_research, "_search", search)
    research = web_research.research_topic("CPU 参数", include_china=False)
    assert not research.missing and len(research.examples) == 2
    assert {host for host, _ in requested} == {"zh.wikipedia.org", "commons.wikimedia.org"}
    material = tmp_path / "private-notes.md"
    material.write_text("# 两款 CPU 对比\n- 比较核心数\n- 比较散热预算\n- 参考功耗测试", encoding="utf-8")
    sources = load_sources([material]) | research.sources
    local = LocalPlanner()
    observed = []

    class OnlinePlanner:
        def ask(self, step, instructions, context, schema):
            assert "数据" in instructions
            assert context["presentation_examples"][1]["url"].endswith("slides.pdf")
            assert any(item.get("source_url") for item in context["sources"])
            observed.append(step)
            return local.ask(step, instructions, context, schema)

    planner = OnlinePlanner() if online else local
    brief = Brief(topic="CPU 参数", audience="同学", minutes=7, slide_count=6)
    outline = workflow.plan_outline(planner, brief, sources, evidence=rank_passages(brief.topic, planning_context(sources)),
                                    presentation_examples=research.examples)
    output = tmp_path / "research.pptx"
    workflow.generate_from_outline(planner, outline, sources, output, font_path=None,
                                   presentation_examples=research.examples)
    deck = Presentation(output)
    assert any("中央处理器负责执行指令" in shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame)
    notes = [slide.notes_slide.notes_text_frame.text for slide in deck.slides if slide.has_notes_slide]
    assert any("zh.wikipedia.org/wiki/" in note for note in notes)
    assert any("CPU_presentation_slides.pdf" in note for note in notes)
    assert all("private-notes" not in query for _, query in requested)
    if online:
        assert observed == ["outline", "deck"]


def test_network_failure_leaves_local_materials_usable(monkeypatch, tmp_path):
    def unavailable(*args):
        raise TimeoutError("search timeout")

    monkeypatch.setattr(web_research, "_search", unavailable)
    research = web_research.research_topic("CPU 参数", include_china=False)
    assert not research.sources and len(research.missing) == 2
    assert research.examples == (web_research.LAYOUT_REFERENCE,)
    material = tmp_path / "notes.md"
    material.write_text("# CPU 核心\n负责执行指令。\n# CPU 功耗\n受负载影响。", encoding="utf-8")
    sources = load_sources([material])
    planner = LocalPlanner()
    brief = Brief(topic="CPU 参数", audience="同学", minutes=5, slide_count=4)
    outline = workflow.plan_outline(planner, brief, sources, presentation_examples=research.examples)
    assert [page.title for page in outline.slides[1:-1]] == ["CPU 核心", "CPU 功耗"]
    output = tmp_path / "local.pptx"
    workflow.generate_from_outline(planner, outline, sources, output, font_path=None,
                                   presentation_examples=research.examples)
    assert len(inspect_deck(output).slides) == 4
