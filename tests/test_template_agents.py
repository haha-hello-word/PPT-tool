import json
from types import SimpleNamespace

import pytest
from ppt_agent import template_agents

from ppt_agent.planner import PlanningError
from ppt_agent.template_agents import (
    Operation, OutlinePage, PageEdit, TemplateBrief, TemplateOutline,
    ContentBlock, PLACEHOLDER_TEXT, ProfileCopy, TitleBox, _clear_unmapped_examples,
    _compose_profile, _ensure_title,
    plan_outline, validate_edit,
)
from ppt_agent.template_catalog import PILOT_LIBRARY
from ppt_agent.template_profiles import PROFILES, profile_for
from ppt_agent.templates import TemplateLibrary


def test_normalizes_model_operation_metadata():
    page = PageEdit.model_validate({
        "source_page": 1,
        "operations": [
            {"action": "keep", "target": 1, "bounds": [0, 0, 20, 20]},
            {"action": "edit", "role": "title", "text": "标题", "bounds": [5, 5, 90, 30]},
            {"action": "add", "role": "body", "text": r"第一行\n第二行",
             "bounds": [5, 40, 90, 50], "font_size": 12, "color": "#123456"},
        ],
    })
    assert page.operations[0].target == "1" and page.operations[0].bounds is None
    assert page.operations[1].action == "add"
    assert page.operations[2].font_size == 16
    assert page.operations[2].color == "123456"
    assert page.operations[2].text.splitlines() == ["第一行", "第二行"]


def test_preserves_groups_and_clears_unused_sample_text():
    pages = {1: [
        {"id": "1", "text": "", "group": True, "sample_data": False, "editable_text": False},
        {"id": "1.1", "text": "原模板示例", "group": False, "sample_data": False, "editable_text": True},
        {"id": "2", "text": "", "group": False, "sample_data": True, "editable_text": False},
    ]}
    page = PageEdit(source_page=1, operations=[
        Operation(action="delete", target="1"),
        Operation(action="add", role="title", text="新标题", bounds=(0, 0, 30, 30)),
    ])
    _clear_unmapped_examples(page, pages)
    validate_edit(page, pages, (100, 100))
    assert [(op.action, op.target, op.text) for op in page.operations] == [
        ("add", None, "新标题"), ("edit", "1.1", ""), ("delete", "2", None),
    ]
    page.operations.append(Operation(action="delete", target="999"))
    with pytest.raises(PlanningError, match="对象 ID"):
        validate_edit(page, pages, (100, 100))


def test_outline_retry_reports_time_violation():
    contexts = []

    def ask(step, instructions, context, schema):
        contexts.append(dict(context))
        seconds = 65 if len(contexts) == 1 else 60
        return TemplateOutline(slides=[
            OutlinePage(title="标题", purpose="目的", points=[], seconds=seconds, source_page=1),
        ])

    result = plan_outline(SimpleNamespace(ask=ask), TemplateBrief(topic="主题", audience="观众", minutes=1),
                          [], (None, (100, 100), {1: []}, {}))
    assert contexts[1]["validation_errors"] == ["实际共 65 秒，最多 60 秒"]
    assert result.slides[0].seconds == 60


def test_recovers_a_title_mislabeled_as_heading():
    page = PageEdit(source_page=1, operations=[
        Operation(action="add", role="heading", text="生涯规划", bounds=(0, 0, 70, 20)),
    ])
    spec = OutlinePage(title="生涯规划", purpose="开场", points=[], seconds=10, source_page=1)
    _ensure_title(page, spec, None, (100, 100), b"")
    assert len(page.operations) == 1 and page.operations[0].role == "title"


def test_missing_title_uses_model_placement_and_confirmed_title():
    def place(step, instructions, context, pictures, schema):
        assert step == "template_title_box" and schema is TitleBox
        assert context["title"] == "生涯规划" and pictures["模板原页"] == b"png"
        return TitleBox(bounds=(5, 5, 75, 20), font_size=29, color="334455")

    page = PageEdit(source_page=1, operations=[
        Operation(action="add", role="body", text="正文", bounds=(5, 37, 80, 31)),
    ])
    spec = OutlinePage(title="生涯规划", purpose="开场", points=[], seconds=10, source_page=1)
    _ensure_title(page, spec, SimpleNamespace(ask_with_images=place), (100, 100), b"png", request_placement=True)
    validate_edit(page, {1: []}, (100, 100))
    assert page.operations[-1].text == spec.title


@pytest.mark.parametrize("profile", list(PROFILES.values()))
@pytest.mark.parametrize("size", [(960, 540), (1440, 810)])
def test_panel_profiles_allocate_editable_nonoverlapping_text(profile, size):
    content = ProfileCopy(title="这是一项实际可讲清楚的行动方案", blocks=[
        ContentBlock(heading="第一项行动", body="围绕听众最关心的问题，先完成访谈记录，再找同伴核对关键证据。"),
        ContentBlock(heading="第二项行动", body="整理修改前后的结果，明确发现如何转化为一次具体调整。"),
    ])
    for source_page in profile.pages:
        page = _compose_profile(content, profile, source_page, size)
        validate_edit(page, {source_page: []}, size)
        text = [op for op in page.operations if op.text]
        for i, first in enumerate(text):
            x, y, w, h = first.bounds
            for second in text[i + 1:]:
                sx, sy, sw, sh = second.bounds
                assert min(x + w, sx + sw) - max(x, sx) <= .001 or min(y + h, sy + sh) - max(y, sy) <= .001
        assert all(op.font_size >= 19 for op in text)


def test_pilot_profiles_match_the_native_template_assets():
    if not PILOT_LIBRARY.is_dir():
        pytest.skip("本地试跑模板没有随代码分发")
    assert all(len(key) == 64 for key in PROFILES)
    assets = [file for file in PILOT_LIBRARY.glob("*.pptx") if file.name.startswith(("#002", "#024", "【朱红】"))]
    assert len(assets) == 3
    assert all(profile_for(file) is not None for file in assets)


def test_detects_unfilled_contact_placeholders():
    assert PLACEHOLDER_TEXT.search("请联系我：[电话/微信]")
    assert PLACEHOLDER_TEXT.search("单击此处添加标题")
    assert not PLACEHOLDER_TEXT.search("班会前可向班委反馈需求。")


@pytest.mark.parametrize(("verdicts", "status", "versions"), [
    ([False, False, False], "passed", [0, 0, 0]),
    ([False, False, True, False], "passed", [0, 0, 0, 1]),
    ([True] * 5, "needs_attention", [0, 1, 2, 3, 4]),
    ([False, None], "review_incomplete", [0]),
])
def test_generation_records_completed_reviews_separately_from_repairs(
    tmp_path, monkeypatch, verdicts, status, versions,
):
    def edit(*args, **kwargs):
        return PageEdit(source_page=1, operations=[
            Operation(action="add", role="title", text="标题", bounds=(0, 0, 35, 25)),
        ])

    problem = template_agents.Issue(page=1, region="正文", severity="required",
                                    problem="文字重叠", acceptance="正文无重叠")
    remaining = iter(verdicts)

    def review(*args, **kwargs):
        verdict = next(remaining)
        if verdict is None:
            raise PlanningError("审核超时")
        return [problem] if verdict else []

    monkeypatch.setattr(template_agents, "_ask_edit", edit)
    monkeypatch.setattr(template_agents, "build_native", lambda source, path, pages: path.touch())
    monkeypatch.setattr(template_agents, "_readback", lambda path, pages: [])
    monkeypatch.setattr(template_agents, "render_candidate",
                        lambda path, folder: {1: folder / "slide-001.png"})
    monkeypatch.setattr(template_agents, "_review", review)
    brief = TemplateBrief(topic="主题", audience="观众", minutes=1)
    outline = TemplateOutline(slides=[
        OutlinePage(title="标题", purpose="开场", points=[], seconds=20, source_page=1),
    ])
    result = template_agents.generate_with_template(None, brief, [], outline, (None, None, {}, {}), tmp_path)
    report = json.loads(result.report.read_text(encoding="utf-8"))
    assert result.status == status and result.review_rounds == len(versions)
    assert result.repairs == versions[-1]
    assert [item["candidate"] for item in report["rounds"]] == [f"candidate-{i}.pptx" for i in versions]
    assert [item["round"] for item in report["rounds"]] == list(range(1, len(versions) + 1))
    assert result.rendered_pages[1].parent.name == f"renders-{versions[-1]}"


def test_online_template_recommendation_uses_theme_audience_and_existing_categories():
    library = SimpleNamespace(search=lambda _: [
        SimpleNamespace(category="大学生职业规划", display_name="蓝粉插画"),
        SimpleNamespace(category="未分类", display_name="自定义模板"),
    ])

    def recommend(step, instructions, context, schema):
        assert step == "recommend_template_category"
        assert context == {"topic": "用户研究", "audience": "职业规划课师生",
                           "categories": {"大学生职业规划": ["蓝粉插画"]}}
        return schema(category="大学生职业规划", reason="适合课堂职业探索")

    recommendation = TemplateLibrary.recommend_category(
        library, "用户研究", "职业规划课师生", SimpleNamespace(ask=recommend),
    )
    assert recommendation.category == "大学生职业规划"
    unknown = SimpleNamespace(ask=lambda step, instructions, context, schema:
                              schema(category="不存在", reason="测试无效分类"))
    with pytest.raises(PlanningError, match="不存在的分类"):
        TemplateLibrary.recommend_category(library, "用户研究", "职业规划课师生", unknown)
