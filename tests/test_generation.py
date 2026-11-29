from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

import pytest
from pydantic import ValidationError

from ppt_agent.pptx_io import build_deck, inspect_deck
from ppt_agent.schemas import ChartBinding, DeckSpec
from ppt_agent.sources import load_sources, read_series

FIXTURES = Path(__file__).resolve().parents[1] / "evals" / "fixtures"
BINDING = ChartBinding(
    material_id="survey_v1", category_column="工具", value_column="人数", unit="人数"
)


@pytest.fixture
def spec():
    return DeckSpec.model_validate_json((FIXTURES / "deck.json").read_bytes())


def test_export_round_trips_native_text_chart_and_workbook(spec, tmp_path):
    sources = load_sources([FIXTURES / "notes.md", FIXTURES / "survey_v1.csv"])
    output = build_deck(spec, sources, tmp_path / "sample.pptx")

    snapshot = inspect_deck(output)
    assert len(snapshot.slides) == 6
    assert snapshot.width_emu * 9 == snapshot.height_emu * 16
    assert snapshot.slides[0].shapes[0].text == "课程数据整理工具调研"
    chart = next(shape for shape in snapshot.slides[3].shapes if shape.kind == "chart")
    assert chart.chart_type == "COLUMN_CLUSTERED"
    assert chart.chart_series == read_series(sources, BINDING)
    assert chart.chart_series.values == [12, 9, 6]

    with ZipFile(output) as deck_zip:
        workbook_name, = [name for name in deck_zip.namelist() if name.endswith(".xlsx")]
        with ZipFile(BytesIO(deck_zip.read(workbook_name))) as workbook:
            sheet = ElementTree.fromstring(workbook.read("xl/worksheets/sheet1.xml"))
            cells = {
                cell.attrib["r"]: cell.findtext("{*}v") for cell in sheet.findall(".//{*}c")
            }
            assert [cells[name] for name in ("B2", "B3", "B4")] == ["12", "9", "6"]


@pytest.mark.parametrize(
    ("content", "message"),
    [
        ("工具,人数,人数\nPython,12,12\n", "表头缺失、为空或重复"),
        ("工具,票数\nPython,12\n", "缺少列 人数"),
        ("工具,人数\nPython,\n", "第 2 行：类别或数值为空"),
        ("工具,人数\nPython,nan\n", "第 2 行：数值必须有限"),
    ],
)
def test_csv_validation_reports_location(content, message, tmp_path):
    source = tmp_path / "survey_v1.csv"
    source.write_text(content, encoding="utf-8")
    with pytest.raises(ValueError, match=message):
        read_series(load_sources([source]), BINDING)


def test_validation_preserves_existing_output_if_evidence_changed(spec, tmp_path):
    notes = tmp_path / "notes.md"
    notes.write_text("更新后的笔记", encoding="utf-8")
    output = tmp_path / "sample.pptx"
    output.write_bytes(b"previous version")

    with pytest.raises(ValueError, match="来源与材料快照不符"):
        build_deck(spec, load_sources([notes, FIXTURES / "survey_v1.csv"]), output)
    assert output.read_bytes() == b"previous version"


def test_spec_rejects_chart_layout_without_binding(spec):
    raw = spec.model_dump()
    raw["slides"][3]["chart"] = None
    with pytest.raises(ValidationError, match="柱状图布局必须绑定 CSV"):
        DeckSpec.model_validate(raw)
