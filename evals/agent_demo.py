"""Exercise generation and two localized repairs without model credentials."""

import argparse
import json
from pathlib import Path

from ppt_agent.planner import ReplayPlanner
from ppt_agent.pptx_io import inspect_deck
from ppt_agent.schemas import Brief, EditScope, ObjectRef
from ppt_agent.sources import load_sources
from ppt_agent.workflow import generate_from_outline, initialize, plan_outline, propose_edit

FIXTURES = Path(__file__).with_name("fixtures")


def run(output: Path, font: Path, font_index: int) -> dict:
    output.mkdir(parents=True)
    planner = ReplayPlanner.load(FIXTURES / "agent_replay.json")
    materials = load_sources([FIXTURES / "notes.md", FIXTURES / "survey_v1.csv"])
    brief = Brief(topic="课程数据整理工具调研", audience="课程老师和同学", minutes=5, slide_count=6)
    outline = plan_outline(planner, brief, materials)
    base = output / "base.pptx"
    generate_from_outline(planner, outline, materials, base, font_path=font, font_index=font_index)
    store = initialize(output / "project", base, generated=True)
    original, _ = store.active()
    slide = inspect_deck(original.path).slides[3]
    scopes = [
        EditScope(target=ObjectRef(slide_id=slide.slide_id, shape_id=shape.shape_id), fields={field})
        for shape, field in [(slide.shapes[0], "text"), (slide.shapes[-1], "chart_series")]
    ]
    run_id, report = propose_edit(
        store, planner, "仅更新第 4 页标题及图表数据", scopes,
        load_sources([FIXTURES / "survey_v2.csv"]),
        font_path=font, font_index=font_index,
    )
    confirmed = store.confirm(run_id)
    assert not planner.responses["repair_deck"] and not planner.responses["repair_edit"]
    assert store.checkout() == original
    return {"base": str(original.path), "edited": str(confirmed.path), "report": report.model_dump(mode="json")}


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("output", type=Path)
    parser.add_argument("--font", type=Path, required=True)
    parser.add_argument("--font-index", type=int, default=0)
    args = parser.parse_args()
    print(json.dumps(run(args.output, args.font, args.font_index), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
