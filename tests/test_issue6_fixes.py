"""Regression coverage for restyling and credential boundaries."""

from dataclasses import asdict
from io import BytesIO
import json
from pathlib import Path
from urllib.error import HTTPError
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches
import pytest

from ppt_agent import workflow
from ppt_agent.planner import ApiPlanner, PlanningError, _NoRedirect
from ppt_agent.pptx_io import build_deck, inspect_deck
from ppt_agent.schemas import Brief, DeckSpec, Outline
from ppt_agent.sources import load_sources
from ppt_agent.template_design import ART_PREFIX

FIXTURES = Path(__file__).resolve().parents[1] / "evals" / "fixtures"
FAKE_KEY = "synthetic-credential-do-not-use-57421"


def raster(color):
    stream = BytesIO()
    Image.new("RGB", (30, 30), color).save(stream, "PNG")
    stream.seek(0)
    return stream


def test_template_keeps_chart_native_and_suppresses_clashing_graphics(tmp_path):
    template = Presentation()
    template.slide_width, template.slide_height = Inches(13.33), Inches(7.5)
    cover = template.slides.add_slide(template.slide_layouts[6])
    cover.shapes.add_picture(raster((150, 130, 120)), 0, 0, template.slide_width, template.slide_height)
    content = template.slides.add_slide(template.slide_layouts[6])
    overlap = content.shapes.add_shape(MSO_SHAPE.OVAL, Inches(5), Inches(4), Inches(1), Inches(1))
    overlap.name = "侵入图表的圆形"
    footer = content.shapes.add_picture(raster((155, 35, 45)), Inches(12.8), Inches(7.1), Inches(.35), Inches(.35))
    footer.name = "角标图片"
    stream = BytesIO()
    template.save(stream)
    deck_spec = DeckSpec.model_validate_json((FIXTURES / "deck.json").read_bytes())
    sources = load_sources([FIXTURES / "notes.md", FIXTURES / "survey_v1.csv"])
    output = build_deck(deck_spec, sources, tmp_path / "candidate.pptx", template=stream.getvalue())
    pages = inspect_deck(output).slides
    assert any(shape.kind == "picture" for shape in pages[0].shapes)
    chart_page = next(page for page in pages if any(shape.chart_series for shape in page.shapes))
    chart = next(shape for shape in chart_page.shapes if shape.chart_series)
    assert chart.chart_background and chart.color and chart.chart_series.values == [12, 9, 6]
    assert [shape.name for shape in chart_page.shapes if shape.name.startswith(ART_PREFIX)] == [ART_PREFIX + "角标图片"]


def test_existing_deck_template_candidate_keeps_native_content_and_can_undo(tmp_path):
    spec = DeckSpec.model_validate_json((FIXTURES / "deck.json").read_bytes())
    sources = load_sources([FIXTURES / "notes.md", FIXTURES / "survey_v1.csv"])
    original = build_deck(spec, sources, tmp_path / "original.pptx")
    store = workflow.initialize(tmp_path / "project", original, generated=False)
    base, _ = store.active()
    template = Presentation()
    slide = template.slides.add_slide(template.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(236, 244, 251)
    slide.shapes.add_picture(raster((7, 150, 185)), Inches(9.55), Inches(7.1), Inches(.25), Inches(.25))
    slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(3.5), Inches(4), Inches(1), Inches(1))
    style = BytesIO()
    template.save(style)
    candidate = workflow.stage_template(store, style.getvalue(), "课堂模板")
    assert store.active()[0] == base
    status = store.status()["candidates"][0]
    assert status["patch"]["template_name"] == "课堂模板" and status["report"]["summary"]
    confirmed = store.confirm(candidate)
    old, new = inspect_deck(base.path), inspect_deck(confirmed.path)
    assert new.slides[0].background == (236, 244, 251)
    assert any(shape.kind == "picture" and shape.name.startswith(ART_PREFIX) for shape in new.slides[0].shapes)
    for before, after in zip(old.slides, new.slides, strict=True):
        assert before.shapes == [shape for shape in after.shapes if not shape.name.startswith(ART_PREFIX)]
    with ZipFile(base.path) as a, ZipFile(confirmed.path) as b:
        assert all(a.read(name) == b.read(name) for name in a.namelist() if "charts/" in name or "embeddings/" in name)
    assert store.checkout() == base


def test_configured_key_not_serialized_into_requests_or_errors(monkeypatch):
    api = ApiPlanner.configure("https://example.com/v1", "course-model", FAKE_KEY)
    assert FAKE_KEY not in repr(api) and FAKE_KEY not in str(asdict(api))
    assert _NoRedirect().redirect_request(None, None, 302, "", {}, "https://example.org") is None
    brief = Brief(topic="校园项目", audience="同学", minutes=2, slide_count=6)
    good = json.loads((FIXTURES / "agent_replay.json").read_text(encoding="utf-8"))["outline"][0]
    calls = []

    def fake_send(request, timeout):
        calls.append(request)
        assert request.get_header("Authorization") == "Bearer " + FAKE_KEY
        assert FAKE_KEY.encode() not in request.data
        assert "Authorization" not in request.headers
        assert request.full_url == "https://example.com/v1/chat/completions"
        return BytesIO(json.dumps({"choices": [{"message": {"content": json.dumps(good)}}]}).encode())

    monkeypatch.setattr("ppt_agent.planner.urlopen", fake_send)
    workflow.plan_outline(api, brief, {})
    with pytest.raises(PlanningError, match="任务内容包含当前 API 密钥"):
        workflow.plan_outline(api, brief.model_copy(update={"topic": FAKE_KEY}), {})
    assert len(calls) == 1

    good["slides"][0]["title"] = FAKE_KEY
    with pytest.raises(PlanningError, match="已丢弃") as echoed:
        workflow.plan_outline(api, brief, {})
    assert FAKE_KEY not in str(echoed.value)

    def server_error(*args, **kwargs):
        raise HTTPError("https://example.com", 401, FAKE_KEY, {}, BytesIO(FAKE_KEY.encode()))

    monkeypatch.setattr("ppt_agent.planner.urlopen", server_error)
    with pytest.raises(PlanningError, match="HTTP 401") as http_error:
        workflow.plan_outline(api, brief, {})
    assert FAKE_KEY not in str(http_error.value) and http_error.value.__suppress_context__

    with pytest.raises(PlanningError, match="只把密钥"):
        ApiPlanner.configure("https://example.com/" + FAKE_KEY, "course-model", FAKE_KEY)


def test_model_response_echo_creates_no_pptx(monkeypatch, tmp_path):
    fixture = json.loads((FIXTURES / "agent_replay.json").read_text(encoding="utf-8"))
    outline = Outline.model_validate(fixture["outline"][0])
    deck = fixture["deck"][0]
    deck["slides"][0]["body"] = [FAKE_KEY]
    response = {"choices": [{"message": {"content": json.dumps(deck)}}]}
    monkeypatch.setattr("ppt_agent.planner.urlopen", lambda *_, **__: BytesIO(json.dumps(response).encode()))
    api = ApiPlanner.configure("https://example.com", "course-model", FAKE_KEY)
    with pytest.raises(PlanningError, match="已丢弃"):
        workflow.generate_from_outline(api, outline, {}, tmp_path / "result.pptx", font_path=None)
    assert list(tmp_path.iterdir()) == []
