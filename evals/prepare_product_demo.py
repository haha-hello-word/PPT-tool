"""Prepare the packaged walkthrough using the course survey and standard PPTX tools."""

from collections import Counter
import json
from pathlib import Path
from tempfile import TemporaryDirectory

from PIL import Image

from ppt_agent import workflow
from ppt_agent.fonts import discover_font, family_name
from ppt_agent.pptx_io import build_deck, inspect_deck
from ppt_agent.qa import check_generation, make_preview
from ppt_agent.restyle import restyle_deck
from ppt_agent.schemas import ChartBinding, DeckSpec, ObjectRef, Outline
from ppt_agent.sources import load_sources
from ppt_agent.template_catalog import PILOT_LIBRARY
from ppt_agent.template_native import render_candidate
from ppt_agent.templates import TemplateLibrary
from ppt_agent.web_research import LAYOUT_REFERENCE


ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "evals" / "fixtures"
OUTPUT = ROOT / "ppt_agent" / "demo_assets"
EDITED_TITLE = "课程问卷中 Python 选择人数最多"


def main():
    font = discover_font()
    if font is None:
        raise SystemExit("制作演示预览需要可用的中文字体。")
    font_path, font_index = font
    font_name = family_name(font_path, font_index)
    library = TemplateLibrary(PILOT_LIBRARY)
    count, errors = library.scan()
    entries = library.search("")
    matches = library.search("第一PPT素材", category="科技风格")
    selected = next(entry for entry in matches if entry.name == "第一PPT素材 (3)")
    sources = load_sources([FIXTURES / name for name in ("notes.md", "survey_v1.csv", "survey_v2.csv")])
    replay = json.loads((FIXTURES / "agent_replay.json").read_text(encoding="utf-8"))
    outline = Outline.model_validate(replay["outline"][0])
    before_title = outline.slides[3].title
    outline.slides[3].title = EDITED_TITLE
    deck = DeckSpec.model_validate_json((FIXTURES / "deck.json").read_bytes())
    deck.slides[3].title = EDITED_TITLE
    deck.theme = "technology"
    OUTPUT.mkdir(parents=True, exist_ok=True)

    with TemporaryDirectory(dir=OUTPUT) as temporary:
        seed = Path(temporary) / "seed.pptx"
        base = Path(temporary) / "base.pptx"
        build_deck(deck, sources, seed, font_name=font_name, presentation_examples=(LAYOUT_REFERENCE,))
        restyle_deck(seed, library.read(selected), base)
        store = workflow.initialize(Path(temporary) / "project", base, generated=True)
        snapshot = inspect_deck(base)
        check_generation(snapshot, font_path, font_index)
        slide = snapshot.slides[3]
        chart = next(shape for shape in slide.shapes if shape.kind == "chart")
        target = ObjectRef(slide_id=slide.slide_id, shape_id=chart.shape_id)
        binding = ChartBinding(material_id="survey_v2", category_column="工具", value_column="人数", unit="人数")
        run = workflow.stage_chart_data(store, target, chart.chart_series, binding, sources)
        version = store.confirm(run)
        workflow.export_pptx(version.path, OUTPUT / "survey-demo.pptx", store=store)

        def render(path, document, folder, names):
            try:
                native = render_candidate(path, Path(temporary) / folder)
            except RuntimeError as exc:
                print(f"使用本地近似预览。{exc}")
                native = {}
            for index, name in names.items():
                if index in native:
                    with Image.open(native[index]) as raw:
                        image = raw.convert("RGB")
                else:
                    image, _ = make_preview(document, document.slides[index - 1].slide_id, font_path,
                                            font_index=font_index)
                image.thumbnail((568, 320), Image.Resampling.LANCZOS)
                image.save(OUTPUT / name, optimize=True)

        render(base, snapshot, "before", {i: f"slide-{i}.png" for i in range(1, len(snapshot.slides) + 1)})
        final = inspect_deck(version.path)
        render(version.path, final, "after", {4: "revision.png"})
        final_chart = next(shape.chart_series for shape in final.slides[3].shapes if shape.kind == "chart")

    (OUTPUT / "walkthrough.json").write_text(json.dumps({
        "files": count,
        "errors": len(errors),
        "entries": len(entries),
        "categories": dict(sorted(Counter(entry.category for entry in entries).items())),
        "templates": [{"name": entry.display_name, "category": entry.category, "pages": entry.slide_count}
                      for entry in entries],
        "template": selected.display_name,
        "template_pages": selected.slide_count,
        "materials": {source.path.name: source.text for source in sources.values()},
        "background_reference": {
            "title": "国家统计局",
            "url": "https://www.stats.gov.cn/",
            "excerpt": "用于演示境内资料来源入口。展示问卷结果时，应说明统计口径和调查范围。",
        },
        "structure_reference": {"title": LAYOUT_REFERENCE.title, "url": LAYOUT_REFERENCE.url,
                                "guidance": LAYOUT_REFERENCE.guidance},
        "outline": outline.model_dump(),
        "before_title": before_title,
        "chart_before": dict(zip(chart.chart_series.categories, chart.chart_series.values, strict=True)),
        "chart_after": dict(zip(final_chart.categories, final_chart.values, strict=True)),
    }, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
