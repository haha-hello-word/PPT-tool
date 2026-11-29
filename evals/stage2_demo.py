"""Run the second milestone using the two versions of the course survey."""

import argparse
import json
from pathlib import Path

from ppt_agent.pptx_io import build_deck, inspect_deck
from ppt_agent.schemas import ChartBinding, DeckSpec, EditScope, ObjectRef, Patch, ReplaceText, UpdateChart
from ppt_agent.sources import load_sources
from ppt_agent.versions import VersionStore
from ppt_agent.workflow import initialize, start_edit

FIXTURES = Path(__file__).with_name("fixtures")


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("directory", type=Path, help="用于本次演示的新目录")
    args = parser.parse_args()
    args.directory.mkdir(parents=True)
    spec = DeckSpec.model_validate_json((FIXTURES / "deck.json").read_bytes())
    sources = load_sources([FIXTURES / name for name in ("notes.md", "survey_v1.csv", "survey_v2.csv")])
    seed = build_deck(spec, sources, args.directory / "base.pptx")
    store = initialize(args.directory / "project", seed, generated=True)
    base, _ = store.active()
    slide = inspect_deck(base.path).slides[3]
    title = slide.shapes[0]
    chart = next(shape for shape in slide.shapes if shape.kind == "chart")
    title_ref = ObjectRef(slide_id=slide.slide_id, shape_id=title.shape_id)
    chart_ref = ObjectRef(slide_id=slide.slide_id, shape_id=chart.shape_id)
    patch = Patch(
        base_version_id=base.version_id,
        base_sha256=base.sha256,
        allowed=[
            EditScope(target=title_ref, fields={"text"}),
            EditScope(target=chart_ref, fields={"chart_series"}),
        ],
        operations=[
            ReplaceText(
                op="replace_text", target=title_ref, old_text=title.text,
                new_text="新版问卷中 14 人选择 Python",
            ),
            UpdateChart(
                op="update_chart_from_csv", target=chart_ref, expected_series=chart.chart_series,
                binding=ChartBinding(
                    material_id="survey_v2", category_column="工具", value_column="人数", unit="人数",
                ),
            ),
        ],
    )
    (args.directory / "patch.json").write_text(patch.model_dump_json(indent=2), encoding="utf-8")
    run_id, report = start_edit(store, patch, sources)
    assert store.active()[0] == base
    reopened = VersionStore(store.root)
    confirmed = reopened.confirm(run_id)
    assert reopened.confirm(run_id) == confirmed
    assert reopened.checkout() == base
    print(json.dumps({
        "base": str(base.path),
        "confirmed": str(confirmed.path),
        "active_after_undo": base.version_id,
        "report": report.model_dump(mode="json"),
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
