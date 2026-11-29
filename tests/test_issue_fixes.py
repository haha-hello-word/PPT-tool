import json
from io import BytesIO
from pathlib import Path
import shutil

from docx import Document
from PIL import Image
import pytest
from pypdf import PdfWriter
from pptx import Presentation

from ppt_agent.fonts import discover_font
from ppt_agent.media import Illustration, search_images
from ppt_agent.mcp_tools import call_tools
from ppt_agent.planner import ApiPlanner, ReplayPlanner
from ppt_agent.pptx_io import inspect_deck
from ppt_agent.qa import make_preview
from ppt_agent.schemas import Brief
from ppt_agent.sources import load_sources, planning_context
from ppt_agent.themes import THEMES, recommend_theme
from ppt_agent.workflow import generate_from_outline, plan_outline

FIXTURES = Path(__file__).resolve().parents[1] / "evals" / "fixtures"
FONT = Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc")


def _png(color):
    output = BytesIO()
    Image.new("RGB", (120, 90), color).save(output, format="PNG")
    return output.getvalue()


def test_windows_font_discovery_without_environment_font(monkeypatch, tmp_path):
    if not FONT.is_file():
        pytest.skip("TTC fixture unavailable")
    monkeypatch.delenv("PPT_AGENT_FONT", raising=False)
    monkeypatch.delenv("PPT_AGENT_FONT_INDEX", raising=False)
    monkeypatch.setenv("WINDIR", str(tmp_path))
    fonts = tmp_path / "Fonts"
    fonts.mkdir()
    windows_path = fonts / "msyh.ttc"
    shutil.copyfile(FONT, windows_path)
    assert discover_font() == (windows_path, 2)


def test_user_inputs_docx_table_windows_csv_and_image(tmp_path):
    doc = Document()
    doc.add_heading("节能行动", 1)
    doc.add_paragraph("更换高效机组")
    table = doc.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "年度"
    table.cell(0, 1).text = "节约 120 kWh"
    doc_file = tmp_path / "report.docx"
    doc.save(doc_file)
    csv_file = tmp_path / "metrics.csv"
    csv_file.write_bytes("类别,数值\n节约,120\n".encode("gb18030"))
    picture = tmp_path / "设备.webp"
    with Image.open(BytesIO(_png("green"))) as img:
        img.save(picture, format="WEBP")
    sources = load_sources([doc_file, csv_file, picture])
    assert "年度 | 节约 120 kWh" in sources["report"].text
    assert "类别,数值" in sources["metrics"].text
    assert sources["设备"].illustration.png.startswith(b"\x89PNG")
    assert planning_context(sources)[2]["lines"][0]["text"].startswith("用户提供图片")
    pdf = tmp_path / "scan.pdf"
    writer = PdfWriter()
    writer.add_blank_page(width=300, height=300)
    writer.write(pdf)
    with pytest.raises(ValueError, match="没有可提取文字"):
        load_sources([pdf])


def test_green_theme_and_attributed_picture_round_trip(tmp_path):
    picture = Illustration(
        _png("red"), "Turbine", "Author · CC BY 4.0",
        "https://commons.wikimedia.org/wiki/File:Example.jpg", "https://creativecommons.org/licenses/by/4.0/",
    )
    assert recommend_theme("工业数据", "节能减排") == "green"
    assert recommend_theme("论文答辩方案") == "academic"
    assert recommend_theme("人工智能课程") == "technology"
    planner = ReplayPlanner.load(FIXTURES / "agent_replay.json")
    sources = load_sources([FIXTURES / "notes.md", FIXTURES / "survey_v1.csv"])
    outline = plan_outline(planner, Brief(topic="节能减排", audience="同学", minutes=5, slide_count=6), sources)
    path = tmp_path / "styled.pptx"
    generate_from_outline(
        planner, outline, sources, path, theme="green", images={1: picture},
        font_path=FONT if FONT.is_file() else None, font_index=2,
    )
    snapshot = inspect_deck(path)
    cover = snapshot.slides[0]
    assert cover.background == THEMES["green"].cover_ink
    assert snapshot.slides[3].shapes[-1].color == THEMES["green"].accent
    assert any(shape.kind == "picture" for shape in cover.shapes)
    notes = Presentation(path).slides[0].notes_slide.notes_text_frame.text
    assert picture.source_url in notes and picture.license_url in notes
    if FONT.is_file():
        preview, _ = make_preview(snapshot, cover.slide_id, FONT, font_index=2)
        assert preview.getpixel((0, 0)) == THEMES["green"].cover_ink
        assert preview.getpixel((950, 420)) == (255, 0, 0)


def test_deepseek_preset_sends_json_with_thinking_disabled(monkeypatch):
    monkeypatch.setenv("PPT_AGENT_PROVIDER", "deepseek")
    monkeypatch.setenv("DEEPSEEK_API_KEY", "fake-key")
    for key in ("BASE_URL", "MODEL", "API_KEY"):
        monkeypatch.delenv("PPT_AGENT_" + key, raising=False)
    from ppt_agent.schemas import VisualQuery

    def fake_send(request, timeout):
        assert request.full_url == "https://api.deepseek.com/chat/completions"
        payload = json.loads(request.data)
        assert payload["model"] == "deepseek-flash"
        assert payload["thinking"] == {"type": "disabled"}
        return BytesIO(json.dumps({"choices": [{"message": {"content": '{"query":"wind turbine"}'}}]}).encode())

    monkeypatch.setattr("ppt_agent.planner.urlopen", fake_send)
    api = ApiPlanner.from_environment()
    assert "fake-key" not in repr(api)
    assert api.ask("visual_query", "检索", {}, VisualQuery).query == "wind turbine"


def test_image_search_filters_license_and_keeps_source(monkeypatch):
    meta = {"Artist": {"value": "<a>某作者</a>"}, "LicenseShortName": {"value": "CC BY 4.0"},
            "LicenseUrl": {"value": "https://creativecommons.org/licenses/by/4.0/"}}
    info = {
        "thumburl": "https://thumb.wikimedia.org/image.jpg",
        "descriptionurl": "https://commons.wikimedia.org/wiki/File:Image.jpg",
        "mime": "image/jpeg", "extmetadata": meta,
    }
    pages = [
        {"title": "File:Sample", "index": 1, "imageinfo": [info]},
        {"title": "File:Foreign", "index": 2, "imageinfo": [{**info, "thumburl": "https://example.org/a.jpg"}]},
        {"title": "File:Unknown", "index": 3, "imageinfo": [{**info, "extmetadata": {}}]},
    ]
    monkeypatch.setattr("ppt_agent.media.urlopen", lambda *_args, **_kwargs: BytesIO(
        json.dumps({"query": {"pages": pages}}, ensure_ascii=False).encode()
    ))
    result, = search_images("wind turbine")
    assert result.title == "Sample" and "某作者" in result.credit
    assert str(result.source_url).endswith("File:Image.jpg")


def test_stdio_mcp_theme_and_evidence_tools():
    theme, evidence = call_tools([
        ("recommend_ppt_theme", {"topic": "碳中和"}),
        ("find_ppt_evidence", {"query": "碳中和", "materials": [
            {"material_id": "report", "sha256": "snapshot", "lines": [
                {"line": 1, "text": "课程简介"}, {"line": 2, "text": "碳中和技术"},
            ]},
        ]}),
    ])
    assert theme == {"theme": "green"}
    assert evidence["matches"][0]["line"] == 2


def test_selected_local_image_is_sent_to_vision_adapter_and_added_to_evidence(tmp_path, monkeypatch):
    picture = tmp_path / "wind_turbine.png"
    picture.write_bytes(_png("blue"))
    sources = load_sources([picture])

    def fake_send(request, timeout):
        content = json.loads(request.data)["messages"][1]["content"]
        assert json.loads(content[0]["text"]) == {"material_id": "wind_turbine"}
        assert content[1]["image_url"]["url"].startswith("data:image/png;base64,")
        value = {"observations": [{"material_id": "wind_turbine", "description": "画面中有一台风力发电机。"}]}
        return BytesIO(json.dumps({"choices": [{"message": {"content": json.dumps(value)}}]}).encode())

    monkeypatch.setattr("ppt_agent.planner.urlopen", fake_send)
    from ppt_agent.workflow import describe_material_images
    described = describe_material_images(ApiPlanner("https://api.deepseek.com", "deepseek-flash", "example"), sources)
    assert "一台风力发电机" in described["wind_turbine"].text
    assert described["wind_turbine"].digest == sources["wind_turbine"].digest
