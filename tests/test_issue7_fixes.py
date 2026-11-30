"""Regressions for object previews and native chart changes in external decks."""

from io import BytesIO
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches
import pytest

from ppt_agent import workflow
from ppt_agent.pptx_io import inspect_deck
from ppt_agent.qa import highlight_selection
from ppt_agent.schemas import ChartBinding, EditScope, GEOMETRY_FIELDS, ObjectRef
from ppt_agent.sources import load_sources


def chart_deck(path, *, chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED, formula=False):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    data = CategoryChartData()
    data.categories = ["Python", "Excel"]
    data.add_series("人数", [12, 9])
    chart = slide.shapes.add_chart(chart_type, Inches(1), Inches(2), Inches(7), Inches(4), data)
    text = slide.shapes.add_textbox(Inches(1), Inches(.5), Inches(6), Inches(1))
    text.text = "改稿前"
    if formula:
        part = chart.chart.part.chart_workbook.xlsx_part
        buffer = BytesIO()
        with ZipFile(BytesIO(part.blob)) as original, ZipFile(buffer, "w") as revised:
            for name in original.namelist():
                payload = original.read(name)
                if name == "xl/worksheets/sheet1.xml":
                    payload = payload.replace(b"<v>12</v>", b"<f>10+2</f><v>12</v>")
                revised.writestr(name, payload)
        part.blob = buffer.getvalue()
    deck.save(path)


def test_highlights_only_selected_objects_on_current_page(tmp_path):
    path = tmp_path / "preview.pptx"
    chart_deck(path)
    deck = inspect_deck(path)
    before = path.read_bytes()
    page = deck.slides[0]
    photo = Image.new("RGB", (400, 300), "#ededed")
    highlight_selection(photo, deck, page.slide_id, {page.shapes[0].shape_id})
    assert photo.getpixel((40, 100)) == (8, 115, 223)
    assert photo.getpixel((40, 25)) == (237, 237, 237)
    highlight_selection(photo, deck, page.slide_id, {shape.shape_id for shape in page.shapes})
    assert photo.getpixel((40, 25)) == (8, 115, 223)
    assert path.read_bytes() == before


@pytest.mark.parametrize("chart_type", [XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED])
def test_external_chart_resize_preserves_workbook_and_supports_undo(tmp_path, chart_type):
    path = tmp_path / "source.pptx"
    chart_deck(path, chart_type=chart_type)
    store = workflow.initialize(tmp_path / "project", path, generated=False)
    active, _ = store.active()
    page = inspect_deck(active.path).slides[0]
    chart = page.shapes[0]
    target = ObjectRef(slide_id=page.slide_id, shape_id=chart.shape_id)

    class NeverCall:
        def ask(self, *args):
            pytest.fail("缩放应在本地执行")

    with pytest.raises(ValueError, match="勾选"):
        workflow.propose_edit(store, NeverCall(), "将图表缩小50%", [EditScope(target=target, fields={"chart_series"})], {})
    run, report = workflow.propose_edit(store, NeverCall(), "将图表缩小50%",
                                        [EditScope(target=target, fields=set(GEOMETRY_FIELDS))], {})
    assert report.changed_parts == ["ppt/slides/slide1.xml"]
    assert store.active()[0] == active
    edited = store.confirm(run)
    new = inspect_deck(edited.path).slides[0]
    assert new.shapes[1] == page.shapes[1]
    assert new.shapes[0].chart_series == chart.chart_series
    assert new.shapes[0].bounds_emu[2:] == tuple(round(dim * .5) for dim in chart.bounds_emu[2:])
    with ZipFile(active.path) as before, ZipFile(edited.path) as after:
        assert all(before.read(name) == after.read(name) for name in before.namelist() if name not in report.changed_parts)
    assert store.checkout() == active


def test_external_chart_csv_update_rejects_formulas_and_keeps_other_parts(tmp_path):
    source = tmp_path / "new.csv"
    source.write_text("工具,人数\nPython,18\nExcel,5\n", encoding="utf-8")
    sources = load_sources([source])
    binding = ChartBinding(material_id=source.stem, category_column="工具", value_column="人数", unit="人数")
    for formula in (False, True):
        path = tmp_path / f"source-{formula}.pptx"
        chart_deck(path, formula=formula)
        store = workflow.initialize(tmp_path / f"project-{formula}", path, generated=False)
        active, _ = store.active()
        original = inspect_deck(active.path).slides[0]
        chart = original.shapes[0]
        target = ObjectRef(slide_id=original.slide_id, shape_id=chart.shape_id)
        if formula:
            with pytest.raises(ValueError, match="公式"):
                workflow.stage_chart_data(store, target, chart.chart_series, binding, sources)
            assert not store.status()["candidates"]
            continue
        run = workflow.stage_chart_data(store, target, chart.chart_series, binding, sources)
        changed = store.status()["candidates"][0]["report"]["changed_parts"]
        assert len(changed) == 2 and not any("slides/" in name for name in changed)
        edited = store.confirm(run)
        current = inspect_deck(edited.path).slides[0]
        assert current.shapes[0].chart_series.values == [18, 5]
        assert current.shapes[0].bounds_emu == chart.bounds_emu
        assert current.shapes[1] == original.shapes[1]
