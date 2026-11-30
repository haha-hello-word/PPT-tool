"""Regression coverage for save collisions, native fonts, and template generation."""

from pathlib import Path
from zipfile import ZipFile

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches
import pytest

from ppt_agent import workflow
from ppt_agent.planner import ApiPlanner, PlanningError, ReplayPlanner
from ppt_agent.pptx_io import inspect_deck
from ppt_agent.schemas import Brief, TemplateRanking
from ppt_agent.sources import load_sources
from ppt_agent.templates import PRESENTATION_TYPE, TEMPLATE_TYPE, TemplateLibrary
from ppt_agent.versions import ExistingProjectError

FIXTURES = Path(__file__).resolve().parents[1] / "evals" / "fixtures"


def make_template(path: Path, title: str, background=(19, 89, 67)):
    deck = Presentation()
    deck.slide_width = Inches(12)
    deck.slide_height = Inches(7.5)
    master = deck.slide_masters[0]
    master.background.fill.solid()
    master.background.fill.fore_color.rgb = RGBColor(*background)
    slide = deck.slides.add_slide(deck.slide_layouts[0])
    slide.shapes.title.text = title
    deck.save(path)


def test_save_existing_project_creates_new_sibling_workspace_and_exports(tmp_path):
    seed = tmp_path / "candidate.pptx"
    make_template(seed, "封面")
    old = workflow.initialize(tmp_path / "项目成果", seed, generated=True)
    active_before, _ = old.active()
    original_db = old.database.read_bytes()

    with pytest.raises(ExistingProjectError, match="该目录已经有一个项目"):
        workflow.initialize(old.root, seed, generated=True)
    new = workflow.save_new_project(old.root, seed, generated=True)
    assert new.root.parent == old.root
    assert new.root != old.root
    assert old.active()[0] == active_before and old.database.read_bytes() == original_db

    output = old.root / "直接导出.pptx"
    workflow.export_pptx(seed, output, store=old)
    assert output.read_bytes() == seed.read_bytes()
    with pytest.raises(ValueError, match="项目历史目录"):
        workflow.export_pptx(seed, active_before.path, store=old)


def test_apply_font_writes_asian_and_latin_and_can_undo(tmp_path):
    original = tmp_path / "input.pptx"
    make_template(original, "字体验证")
    store = workflow.initialize(tmp_path / "project", original, generated=False)
    before, _ = store.active()

    run_id, report = workflow.stage_project_font(store, "Microsoft YaHei")
    assert report.changes[0].field == "font_families"
    confirmed = store.confirm(run_id).path
    edited = Presentation(confirmed)
    run = edited.slides[0].shapes.title.text_frame.paragraphs[0].runs[0]
    assert run.font.name == "Microsoft YaHei"
    assert run._r.rPr.find(qn("a:ea")).get("typeface") == "Microsoft YaHei"
    assert run.text == "字体验证"
    with ZipFile(before.path) as original_zip, ZipFile(confirmed) as changed_zip:
        for filename in original_zip.namelist():
            if filename not in report.changed_parts:
                assert original_zip.read(filename) == changed_zip.read(filename)
    assert store.checkout() == before


def test_library_uses_native_master_and_replaces_demo_content(tmp_path):
    template = tmp_path / "绿色低碳.pptx"
    make_template(template, "示例文字应被替换")
    raw = template.read_bytes()
    library = TemplateLibrary(tmp_path / "library")
    selected = library.import_file(template, "环保 节能")
    assert library.import_file(template, "低碳").id == selected.id
    library = TemplateLibrary(library.root)
    result, = library.search("节能")
    assert result.id == selected.id and "低碳" in result.keywords
    library.asset(result).unlink()
    assert library.import_file(template).id == result.id
    assert library.read(result) == raw

    planner = ReplayPlanner.load(FIXTURES / "agent_replay.json")
    sources = load_sources([FIXTURES / "notes.md", FIXTURES / "survey_v1.csv"])
    outline = workflow.plan_outline(planner, Brief(topic="调研", audience="同学", minutes=5, slide_count=6), sources)
    output = tmp_path / "模板生成.pptx"
    workflow.generate_from_outline(planner, outline, sources, output, font_path=None, template=library.read(result))
    deck = Presentation(output)
    snapshot = inspect_deck(output)
    assert deck.slide_width == Inches(12)
    assert len(deck.slides) == 6
    assert deck.slides[0].shapes.title.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER
    assert deck.slides[0].shapes.title.text == outline.slides[0].title
    assert snapshot.slides[0].background == (19, 89, 67)
    assert not any(s.text == "示例文字应被替换" for page in snapshot.slides for s in page.shapes)
    assert any(s.chart_series and s.chart_series.values == [12, 9, 6] for s in snapshot.slides[3].shapes)
    assert template.read_bytes() == raw


def test_library_accepts_potx_and_online_ranking_uses_catalog_ids(tmp_path, monkeypatch):
    alpha = tmp_path / "科技蓝.pptx"
    beta = tmp_path / "办公汇报.pptx"
    make_template(alpha, "科技")
    make_template(beta, "业务成果")
    potx = tmp_path / "科技蓝.potx"
    with ZipFile(alpha) as source, ZipFile(potx, "w") as target:
        for filename in source.namelist():
            raw = source.read(filename)
            target.writestr(filename, raw.replace(PRESENTATION_TYPE, TEMPLATE_TYPE) if filename == "[Content_Types].xml" else raw)

    library = TemplateLibrary(tmp_path / "workspace")
    science = library.import_file(potx)
    business = library.import_file(beta)
    assert library.search("科技")[0] == science
    planner = ApiPlanner("https://example.com", "test", "test-distinct-credential")

    def good(self, step, prompt, context, schema):
        assert step == "rank_templates"
        assert {item["id"] for item in context["candidates"]} == {science.id, business.id}
        return TemplateRanking(ids=[business.id])

    monkeypatch.setattr(ApiPlanner, "ask", good)
    assert library.search("科技", planner=planner)[0] == business

    def bad(self, *args):
        raise PlanningError("模型超时")

    notes = []
    monkeypatch.setattr(ApiPlanner, "ask", bad)
    assert library.search("科技", planner=planner, online_failure=notes.append)[0] == science
    assert notes
