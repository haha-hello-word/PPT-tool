from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile
import sqlite3

import pytest
from pptx import Presentation
from pptx.util import Inches

from ppt_agent.editing import apply_patch
from ppt_agent.pptx_io import build_deck, inspect_deck
from ppt_agent.schemas import (
    ChartBinding, DeckSpec, EditScope, MoveResize, ObjectRef, Patch, ReplaceText, UpdateChart,
)
from ppt_agent.sources import load_sources
from ppt_agent.versions import VersionStore
from ppt_agent.workflow import initialize, start_edit

FIXTURES = Path(__file__).resolve().parents[1] / "evals" / "fixtures"
SOURCES = load_sources([FIXTURES / name for name in ("notes.md", "survey_v1.csv", "survey_v2.csv")])


@pytest.fixture
def project(tmp_path):
    base = tmp_path / "base.pptx"
    spec = DeckSpec.model_validate_json((FIXTURES / "deck.json").read_bytes())
    build_deck(spec, SOURCES, base)
    return initialize(tmp_path / "project", base, generated=True)


def title_patch(project):
    base, _ = project.active()
    slide = inspect_deck(base.path).slides[3]
    title = slide.shapes[0]
    ref = ObjectRef(slide_id=slide.slide_id, shape_id=title.shape_id)
    return Patch(
        base_version_id=base.version_id, base_sha256=base.sha256,
        allowed=[EditScope(target=ref, fields={"text"})],
        operations=[ReplaceText(op="replace_text", target=ref, old_text=title.text, new_text="新版问卷结果")],
    )


def test_edit_chart_title_and_geometry_after_reopening(project):
    before, _ = project.active()
    patch = title_patch(project)
    slide = inspect_deck(before.path).slides[3]
    chart = next(shape for shape in slide.shapes if shape.kind == "chart")
    chart_ref = ObjectRef(slide_id=slide.slide_id, shape_id=chart.shape_id)
    title_ref = patch.operations[0].target
    patch.allowed[0].fields.add("left")
    patch.allowed.append(EditScope(target=chart_ref, fields={"chart_series"}))
    patch.operations.extend([
        MoveResize(
            op="move_resize", target=title_ref, expected_bounds=slide.shapes[0].bounds_emu,
            left=Inches(0.9),
        ),
        UpdateChart(
            op="update_chart_from_csv", target=chart_ref, expected_series=chart.chart_series,
            binding=ChartBinding(
                material_id="survey_v2", category_column="工具", value_column="人数", unit="人数",
            ),
        ),
    ])
    run_id, report = start_edit(project, patch, SOURCES)
    assert [change.field for change in report.changes] == ["text", "left", "chart_series"]
    assert len(report.changed_parts) == 3
    assert project.active()[0] == before

    reopened = VersionStore(project.root)
    assert reopened.status()["candidates"][0]["state"] == "pending"
    version = reopened.confirm(run_id)
    assert reopened.confirm(run_id) == version
    after = inspect_deck(version.path).slides[3]
    assert after.shapes[0].text == "新版问卷结果"
    assert after.shapes[0].bounds_emu[0] == Inches(0.9)
    assert after.shapes[-1].chart_series.values == [14, 9, 7]
    assert reopened.checkout() == before
    assert reopened.checkout(version.version_id) == version


def test_stale_base_and_unauthorized_operations_are_blocked(project):
    patch = title_patch(project)
    conflicting = patch.model_copy(deep=True)
    conflicting.allowed[0].fields = {"left"}
    with pytest.raises(ValueError, match="超出授权范围"):
        start_edit(project, conflicting, SOURCES)
    stale_candidate, _ = start_edit(project, patch, SOURCES)
    good_candidate, _ = start_edit(project, patch, SOURCES)
    active = project.confirm(good_candidate)
    with pytest.raises(ValueError, match="活动版本已经变化"):
        project.confirm(stale_candidate)
    with pytest.raises(ValueError, match="基准版本已经变化"):
        start_edit(project, patch, SOURCES)
    assert project.active()[0] == active


def test_external_text_only_updates_the_target_slide_part(tmp_path):
    original = tmp_path / "external.pptx"
    deck = Presentation()
    first = deck.slides.add_slide(deck.slide_layouts[6])
    box = first.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(2))
    box.text = "报告初稿"
    deck.slides.add_slide(deck.slide_layouts[6])
    deck.save(original)

    ref = ObjectRef(slide_id=first.slide_id, shape_id=box.shape_id)
    patch = Patch(
        base_version_id="external", base_sha256=sha256(original.read_bytes()).hexdigest(),
        allowed=[EditScope(target=ref, fields={"text"})],
        operations=[ReplaceText(op="replace_text", target=ref, old_text="初稿", new_text="修订稿")],
    )
    output = tmp_path / "edited.pptx"
    report = apply_patch(original, patch, {}, output, generated=False)
    assert report.changed_parts == ["ppt/slides/slide1.xml"]
    assert inspect_deck(output).slides[0].shapes[0].text == "报告修订稿"
    with ZipFile(original) as old, ZipFile(output) as new:
        assert old.namelist() == new.namelist()
        assert all(old.read(name) == new.read(name) for name in old.namelist() if name not in report.changed_parts)


def test_commit_recovers_after_file_move(project):
    base, _ = project.active()
    run_id, _ = start_edit(project, title_patch(project), SOURCES)
    # Abort the database update after the candidate has already moved.
    with sqlite3.connect(project.database) as db:
        db.executescript("""
            CREATE TRIGGER reject_confirmation BEFORE UPDATE ON project
            BEGIN SELECT RAISE(ABORT, 'simulated failure'); END;
        """)
    with pytest.raises(sqlite3.IntegrityError, match="simulated failure"):
        project.confirm(run_id)
    assert project.active()[0] == base
    assert not (project.root / "candidates" / f"{run_id}.pptx").exists()
    assert (project.root / "versions" / f"{run_id}.pptx").exists()
    with sqlite3.connect(project.database) as db:
        db.execute("DROP TRIGGER reject_confirmation")
    assert VersionStore(project.root).confirm(run_id).version_id == run_id


def test_candidate_discard_and_out_of_bounds_move(project):
    patch = title_patch(project)
    patch.allowed[0].fields.add("left")
    active, _ = project.active()
    target = inspect_deck(active.path).slides[3].shapes[0]
    patch.operations.append(MoveResize(
        op="move_resize", target=patch.operations[0].target, expected_bounds=target.bounds_emu,
        left=-1,
    ))
    with pytest.raises(ValueError, match="越界"):
        start_edit(project, patch, SOURCES)
    assert project.status()["candidates"] == []
    run_id, _ = start_edit(project, title_patch(project), SOURCES)
    project.discard(run_id)
    with pytest.raises(ValueError, match="已经放弃"):
        project.confirm(run_id)
    assert project.active()[0] == active
