from io import BytesIO
import json
from urllib.error import URLError
from urllib.request import Request
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.util import Inches
import pytest

from ppt_agent.domestic_search import _DomesticRedirect, allowed_url
from ppt_agent import domestic_search, template_agents
from ppt_agent.media import Illustration
from ppt_agent.pptx_io import inspect_deck
from ppt_agent.qa import make_preview
from ppt_agent.sources import pptx_page_counts
from ppt_agent.template_agents import Operation, PageEdit, _picture_bounds
from ppt_agent.template_design import is_embedded_picture


def test_movie_and_static_picture_have_distinct_snapshots(tmp_path):
    doc = Presentation()
    slide = doc.slides.add_slide(doc.slide_layouts[6])
    image = BytesIO()
    Image.new("RGB", (32, 20), "blue").save(image, "PNG")
    movie = slide.shapes.add_movie(BytesIO(b"isolated video fixture"), Inches(1), Inches(1), Inches(2), Inches(1),
                                   poster_frame_image=BytesIO(image.getvalue()), mime_type="video/mp4")
    picture = slide.shapes.add_picture(BytesIO(image.getvalue()), Inches(4), Inches(1), Inches(2), Inches(1))
    assert is_embedded_picture(picture) and not is_embedded_picture(movie)
    path = tmp_path / "video.pptx"
    doc.save(path)
    snapshot = inspect_deck(path)
    assert [item.kind for item in snapshot.slides[0].shapes] == ["media", "picture"]
    preview, _ = make_preview(snapshot, slide.slide_id, None)
    assert preview.size[0] > 0
    with ZipFile(path) as package:
        assert any(name.endswith(".mp4") for name in package.namelist())


def test_domestic_host_and_redirect_match_label_boundaries():
    assert allowed_url("https://media.school.edu.cn/cover.png")
    assert not allowed_url("https://fakeedu.cn/cover.png")
    assert not allowed_url("https://school.edu.cn.example.org/cover.png")
    assert not allowed_url("https://foreign.org@school.edu.cn/cover.png")
    with pytest.raises(URLError, match="白名单"):
        _DomesticRedirect().redirect_request(Request("https://school.edu.cn/image"), None, 302, "", {},
                                             "https://foreign.org/image.png")


def test_domestic_search_requests_the_scope_and_discards_unapproved_results(monkeypatch):
    monkeypatch.setenv("PPT_AGENT_SEARCH_API_KEY", "mock-only")
    monkeypatch.delenv("PPT_AGENT_SEARCH_ENDPOINT", raising=False)
    local = {"title": "境内来源", "url": "https://school.edu.cn/deck"}
    foreign = {"title": "境外来源", "url": "https://foreign.org/deck"}

    class Opener:
        def open(self, request, timeout):
            payload = json.loads(request.data)
            query = payload["messages"][0]["content"]
            assert "site:edu.cn" in query and "foreign.org" not in query
            assert payload["resource_type_filter"][0]["type"] == "web"
            return BytesIO(json.dumps({"references": [local, foreign]}).encode())

    monkeypatch.setattr(domestic_search, "build_opener", lambda *args: Opener())
    assert domestic_search.search("演示文稿 site:foreign.org", "web") == [local]


def test_picture_slot_is_preferred_without_covering_template_media():
    edit = PageEdit(source_page=1, operations=[Operation(action="keep", target="2")])
    media = {"id": "2", "bounds": [450, 80, 200, 200], "text": "", "group": False,
             "sample_data": False, "protected_media": True}
    slot = {"id": "1", "picture_slot": True, "bounds": [30, 200, 200, 150]}
    assert _picture_bounds(edit, {1: [slot, media]}, (720, 405)) == slot["bounds"]
    blocked = {**slot, "bounds": media["bounds"]}
    assert _picture_bounds(edit, {1: [blocked, media]}, (720, 405)) != blocked["bounds"]


def test_count_multiple_powerpoint_materials(tmp_path):
    paths = [tmp_path / f"input-{count}.pptx" for count in (3, 5)]
    for path, count in zip(paths, (3, 5), strict=True):
        deck = Presentation()
        for _ in range(count):
            deck.slides.add_slide(deck.slide_layouts[6])
        deck.save(path)
    result = pptx_page_counts([*paths, tmp_path / "other.txt"])
    assert result == [("input-3.pptx", 3), ("input-5.pptx", 5)]


def test_native_build_uses_manual_picture_before_search_and_honors_remove(monkeypatch, tmp_path):
    outline = template_agents.TemplateOutline(slides=[
        template_agents.OutlinePage(title=name, purpose="展示", points=[], seconds=10, source_page=1)
        for name in ("手动", "补图", "留空")
    ])
    brief = template_agents.TemplateBrief(topic="测试", audience="观众", minutes=1, slide_count=3)
    asset = BytesIO()
    Image.new("RGB", (20, 12)).save(asset, "PNG")
    manual = Illustration(asset.getvalue(), "本地图片")
    online = Illustration(asset.getvalue(), "国内图片", "作者", "https://test.edu.cn/source")
    slot = {"id": "1", "picture_slot": True, "bounds": [30, 200, 200, 150]}
    edit = PageEdit(source_page=1, operations=[Operation(action="keep", target="1")])
    seen = []
    monkeypatch.setattr(template_agents, "_ask_edit", lambda *args, **kwargs: edit)
    monkeypatch.setattr(template_agents, "_picture_for_page", lambda _, title, hint: seen.append(title) or online)
    monkeypatch.setattr(template_agents, "_readback", lambda *args: [])
    monkeypatch.setattr(template_agents, "render_candidate", lambda *args: {})
    monkeypatch.setattr(template_agents, "_review", lambda *args, **kwargs: [])

    def build(source, path, pages, *, pictures):
        assert list(pictures) == [1, 2]
        assert pictures[1][2] == "本地图片" and pictures[2][4] == online.source_url
        assert pictures[2][0].read_bytes() == online.png
        path.touch()

    monkeypatch.setattr(template_agents, "build_native", build)
    result = template_agents.generate_with_template(None, brief, [], outline,
                                                   (None, (720, 405), {1: [slot]}, {}), tmp_path,
                                                   pictures={1: manual}, skipped_pictures={3}, use_web=True)
    assert seen == ["补图"] and result.status == "passed"
