"""Regressions for PPTX discovery, source extraction, and replay layout repair."""

import json
from pathlib import Path
import sqlite3

from pptx import Presentation
from pptx.util import Inches
import pytest

from ppt_agent import workflow
from ppt_agent.planner import ReplayPlanner
from ppt_agent.pptx_io import build_deck, inspect_deck
from ppt_agent.qa import LayoutError, check_generation
from ppt_agent.schemas import DeckSpec, Outline
from ppt_agent.sources import load_sources
from ppt_agent.templates import TemplateLibrary

FIXTURES = Path(__file__).resolve().parents[1] / "evals" / "fixtures"


def test_scan_discovers_existing_pptx_in_place_and_upgrades_legacy_catalog(tmp_path):
    with sqlite3.connect(tmp_path / "template-catalog.sqlite3") as db:
        db.execute("""CREATE TABLE templates (
            id TEXT PRIMARY KEY, name TEXT NOT NULL, filename TEXT NOT NULL,
            master_count INTEGER NOT NULL, layouts TEXT NOT NULL, keywords TEXT NOT NULL
        )""")
    folder = tmp_path / "中文文件夹"
    folder.mkdir()
    original = folder / "第一PPT模板 (1).PPTX"
    deck = Presentation()
    page = deck.slides.add_slide(deck.slide_layouts[0])
    page.shapes.title.text = "模板测试"
    deck.save(original)
    (folder / "~$第一PPT模板 (1).pptx").write_bytes(b"lock")
    (folder / "损坏.pptx").write_bytes(b"incorrect format")
    raw = original.read_bytes()

    library = TemplateLibrary(tmp_path)
    count, errors = library.scan()
    assert count == 1 and len(errors) == 1 and "损坏.pptx" in errors[0]
    selected, = library.search("第一PPT")
    assert library.asset(selected) == original
    assert library.read(selected) == raw
    assert list(library.assets.iterdir()) == []

    page.shapes.title.text = "更新后"
    deck.save(original)
    library.scan()
    refreshed, = library.search("更新后")
    assert refreshed.id != selected.id
    assert library.read(refreshed) == original.read_bytes()
    original.unlink()
    assert library.search("") == []


def test_pptx_material_includes_group_and_table_text(tmp_path):
    path = tmp_path / "课件.PPTX"
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = "第一讲"
    group = slide.shapes.add_group_shape()
    group.shapes.add_textbox(0, 0, Inches(2), Inches(1)).text = "组合里的文字"
    table = slide.shapes.add_table(1, 2, 0, 0, Inches(2), Inches(1)).table
    table.cell(0, 0).text = "指标"
    table.cell(0, 1).text = "数值"
    deck.save(path)
    assert load_sources([path])["课件"].text.splitlines() == [
        "[原 PPT 第 1 页]", "第一讲", "组合里的文字", "指标 | 数值",
    ]


def test_replay_without_repair_response_fits_template_and_preserves_text(tmp_path):
    font = Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc")
    if not font.is_file():
        pytest.skip("Linux 测试字体不可用")
    replay = json.loads((FIXTURES / "agent_replay.json").read_text(encoding="utf-8"))
    outline = Outline.model_validate(replay["outline"][0])
    deck_plan = DeckSpec.model_validate(replay["deck"][0])
    planner = ReplayPlanner({"deck": replay["deck"]})
    sources = load_sources([FIXTURES / "notes.md", FIXTURES / "survey_v1.csv"])
    base = tmp_path / "第一PPT模板 (1).pptx"
    template = Presentation()
    template.slide_width, template.slide_height = Inches(10), Inches(7.5)
    template.save(base)
    unfit = build_deck(deck_plan, sources, tmp_path / "before.pptx", template=base.read_bytes())
    with pytest.raises(LayoutError):
        check_generation(inspect_deck(unfit), font, 2)

    output = tmp_path / "final.pptx"
    result = workflow.generate_from_outline(
        planner, outline, sources, output, font_path=font, font_index=2, template=base.read_bytes(),
    )
    snapshot = inspect_deck(output)
    check_generation(snapshot, font, 2)
    chart_slide = snapshot.slides[3]
    body = next(shape for shape in chart_slide.shapes if shape.name == "body")
    assert body.text == "\n".join(deck_plan.slides[3].body)
    assert body.font_size_pt < 18
    assert result == deck_plan and snapshot.width_emu == Inches(10)
    assert next(shape for shape in chart_slide.shapes if shape.name == "chart").chart_series.values == [12, 9, 6]
