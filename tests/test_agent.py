import json
from pathlib import Path

import pytest
from pydantic import ValidationError

from evals.agent_demo import FIXTURES, run
from ppt_agent.planner import ApiPlanner, PlanningError, ReplayPlanner
from ppt_agent.pptx_io import inspect_deck
from ppt_agent.schemas import Brief, Outline
from ppt_agent.sources import load_sources
from ppt_agent.workflow import plan_outline

SYSTEM_FONT = Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc")


@pytest.mark.skipif(not SYSTEM_FONT.is_file(), reason="Linux 测试字体不可用")
def test_offline_replay_generates_and_repairs_deck_and_edit(tmp_path):
    report = run(tmp_path / "demo", SYSTEM_FONT, 2)
    before = inspect_deck(Path(report["base"]))
    after = inspect_deck(Path(report["edited"]))
    assert before.slides[3].shapes[-1].chart_series.values == [12, 9, 6]
    assert after.slides[3].shapes[-1].chart_series.values == [14, 9, 7]
    assert after.slides[3].shapes[0].text == "新版问卷中 14 人选择 Python"
    assert before.slides[:3] == after.slides[:3]
    assert before.slides[4:] == after.slides[4:]


def test_model_adapter_sends_and_validates_structured_response(monkeypatch):
    sample = json.loads((FIXTURES / "agent_replay.json").read_text())["outline"][0]

    def receive(request, timeout):
        from io import BytesIO

        assert request.full_url == "https://example.com/v1/chat/completions"
        assert request.get_header("Authorization") == "Bearer test-key"
        payload = json.loads(request.data)
        assert payload["model"] == "example-model"
        assert payload["response_format"] == {"type": "json_object"}
        context = json.loads(payload["messages"][1]["content"])
        assert context["brief"]["slide_count"] == 6
        return BytesIO(json.dumps({"choices": [{"message": {"content": json.dumps(sample)}}]}).encode())

    monkeypatch.setattr("ppt_agent.planner.urlopen", receive)
    planner = ApiPlanner("https://example.com/v1", "example-model", "test-key")
    brief = Brief(topic="测试", audience="同学", minutes=5, slide_count=6)
    outline = plan_outline(planner, brief, load_sources([FIXTURES / "notes.md"]))
    assert outline == Outline.model_validate(sample)


def test_replay_rejects_missing_or_invalid_response():
    planner = ReplayPlanner({"outline": [{"slides": []}]})
    with pytest.raises(PlanningError, match="结构"):
        planner.ask("outline", "", {}, Outline)
    with pytest.raises(PlanningError, match="缺少"):
        planner.ask("outline", "", {}, Outline)


def test_brief_rejects_out_of_scope_page_count():
    with pytest.raises(ValidationError):
        Brief(topic="测试", audience="同学", minutes=5, slide_count=11)
