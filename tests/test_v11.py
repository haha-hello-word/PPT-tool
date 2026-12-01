from io import BytesIO
from zipfile import ZipFile

from PIL import Image
from lxml import html
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

from ppt_agent import china_search, web_research, workflow
from ppt_agent.local_planner import LocalPlanner
from ppt_agent.media import fetch_illustration, search_china_images
from ppt_agent.pptx_io import build_deck, inspect_template_cover
from ppt_agent.schemas import Brief, DeckSpec, SlideSpec
from ppt_agent.sources import load_sources
from ppt_agent.template_profile import describe_template


def png():
    output = BytesIO()
    Image.new("RGB", (50, 50), "#3c7fad").save(output, "PNG")
    return output.getvalue()


def test_local_movie_template_is_adapted_and_uses_static_poster(tmp_path):
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    slide.shapes.add_textbox(Inches(.5), Inches(.5), Inches(4), Inches(1)).text = "样例文字区"
    slide.shapes.add_movie(BytesIO(b"movie fixture"), Inches(8.5), Inches(.2), Inches(1.2), Inches(.6),
                           poster_frame_image=BytesIO(png()), mime_type="video/mp4")
    buf = BytesIO()
    presentation.save(buf)
    source = buf.getvalue()
    assert inspect_template_cover(source).slides[0]._slide_art
    profile = describe_template(source, "任意导入模板")
    assert profile.media_count == 1 and profile.page_map["cover"] == (1,)

    spec = DeckSpec(slides=[SlideSpec(layout="cover" if i == 0 else "bullets", title=f"新标题 {i}",
                                     body=["新正文"]) for i in range(4)])
    destination = build_deck(spec, {}, tmp_path / "out.pptx", template=source, template_pages=profile.page_map)
    exported = Presentation(destination)
    assert all(shape.shape_type != MSO_SHAPE_TYPE.MEDIA for page in exported.slides for shape in page.shapes)
    assert any(shape.shape_type == MSO_SHAPE_TYPE.PICTURE for shape in exported.slides[0].shapes)
    assert Presentation(BytesIO(source)).slides[0].shapes[-1].shape_type == MSO_SHAPE_TYPE.MEDIA
    with ZipFile(destination) as package:
        assert not any(name.endswith(".mp4") for name in package.namelist())


def test_chinese_reference_table_retains_units_and_is_used_in_ppt(tmp_path, monkeypatch):
    monkeypatch.delenv("BOCHA_API_KEY", raising=False)
    website = "https://www.stats.gov.cn/sj/zxfb/"
    article_url = website + "202609/t20260930_123.html"
    index = html.fromstring(f'<a href="{article_url}">制造业采购经理指数月度数据公报</a>')
    article = html.fromstring('''<article><p>这期国家统计局发布了制造业采购经理指数的统计结果，包含两个统计期间的完整对照值。</p>
        <table><tr><th colspan="3">单位：%</th></tr>
        <tr><th rowspan="2"></th><th rowspan="2">PMI</th><th>分类</th></tr><tr><th>生产</th></tr>
        <tr><td>2026年8月</td><td>49.2</td><td>50.1</td></tr>
        <tr><td>2026年9月</td><td>49.4</td><td>50.3</td></tr></table>
        <img src="https://www.stats.gov.cn/sj/graph.png"><img src="https://example.com/must-not-download.png"></article>''')
    monkeypatch.setattr(china_search, "INDEXES", (("国家统计局", website),))
    monkeypatch.setattr(china_search, "IMAGE_INDEXES", china_search.INDEXES)
    monkeypatch.setattr(china_search, "_document", {website: index, article_url: article}.__getitem__)
    monkeypatch.setattr(web_research, "_search", lambda *args: [])
    research = web_research.research_topic("制造业采购经理指数")
    table = next(source for source in research.sources.values() if source.path.suffix == ".csv")
    assert table.text.splitlines() == ["统计期,PMI（%）", "2026年8月,49.2", "2026年9月,49.4"]
    assert table.source_url == article_url
    results = search_china_images("制造业采购经理指数")
    assert len(results) == 1 and str(results[0].source_url) == article_url and results[0].license == "授权待核对"
    assert not china_search.is_china_image("https://www.stats.gov.cn.example.com/sj/image.png")
    monkeypatch.setattr(china_search, "download_image", lambda url, limit: png())
    artwork = fetch_illustration(results[0])
    assert artwork.source_url == article_url and artwork.png.startswith(b"\x89PNG")

    text = tmp_path / "notes.md"
    text.write_text("本次报告以公开发布的月度统计为主。", encoding="utf-8")
    sources = load_sources([text]) | research.sources
    brief = Brief(topic="制造业采购经理指数", audience="同学", minutes=5, slide_count=4)
    outline = workflow.plan_outline(LocalPlanner(), brief, sources)
    target = tmp_path / "data.pptx"
    workflow.generate_from_outline(LocalPlanner(), outline, sources, target, font_path=None)
    page = Presentation(target).slides[2]
    chart = next(shape.chart for shape in page.shapes if shape.has_chart)
    assert list(chart.series[0].values) == [49.2, 49.4]
    assert article_url in page.notes_slide.notes_text_frame.text
