"""Validate and apply version-bound changes to native PowerPoint objects."""

from copy import copy
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn

from ppt_agent.pptx_io import _inspect_shape, _pending_output, inspect_deck, set_run_family
from ppt_agent.qa import check_edit
from ppt_agent.schemas import (
    Change, ChartSeries, CheckReport, MoveResize, Patch, ReplaceText, SetFont, SetFontSizes, UpdateChart,
)
from ppt_agent.sources import SourceIndex, read_series
from ppt_agent.template_design import is_embedded_picture
from ppt_agent.text_sizes import text_run_sizes


def _replace(slide, shape, operation: ReplaceText, generated: bool):
    if not shape.has_text_frame or (not generated and shape.shape_type != MSO_SHAPE_TYPE.TEXT_BOX):
        raise ValueError("请选择含文字的顶层文本框；外部文稿仅支持普通文本框的文字替换。")
    frame = shape.text_frame
    old_text = frame.text
    matches = [
        run for paragraph in frame.paragraphs for run in paragraph.runs
        if operation.old_text in run.text
    ]
    if len(matches) != 1 or old_text.count(operation.old_text) != 1:
        raise ValueError("旧文字必须唯一命中同一个格式片段")
    run = matches[0]
    properties = run._r.rPr
    if not generated and properties is not None and properties.find(qn("a:hlinkClick")) is not None:
        raise ValueError("外部文稿中的超链接文字暂不支持替换")
    expected = old_text.replace(operation.old_text, operation.new_text, 1)
    run.text = run.text.replace(operation.old_text, operation.new_text, 1)
    change = Change(target=operation.target, field="text", before=old_text, after=expected)
    text_node = run._r.find(qn("a:t"))
    path = slide._element.getroottree().getelementpath(text_node)
    return change, path, text_node.text


def _verify_external_slide(original: bytes, candidate: bytes, approved) -> None:
    before = parse_xml(original)
    after = parse_xml(candidate)
    for path, field, replacement in approved:
        original_node = before.find(path)
        candidate_node = after.find(path)
        if original_node is None or candidate_node is None:
            raise ValueError("外部文稿的目标节点与预期不一致")
        if field == "font":
            set_run_family(original_node, replacement)
        elif field == "font_size":
            original_node.get_or_add_rPr().set("sz", str(replacement))
        elif field == "text":
            original_node.text = replacement
        else:
            original_node.set(field, str(replacement))
    if etree.tostring(before, method="c14n", with_comments=True) != etree.tostring(
        after, method="c14n", with_comments=True
    ):
        raise ValueError("外部文稿的目标页包含额外的 XML 差异")


def _set_font(slide, shape, operation: SetFont):
    current = _inspect_shape(shape)
    if current.kind != "text" or current.font_families != operation.expected_families or not current.text:
        raise ValueError("无法匹配要更改字体的文字对象")
    paths = []
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            paths.append(slide.element.getroottree().getelementpath(run._r))
            set_run_family(run._r, operation.family)
    return Change(
        target=operation.target, field="font_families", before=current.font_families, after=[operation.family],
    ), paths


def _set_font_sizes(slide, shape, operation: SetFontSizes):
    if not shape.has_text_frame or not shape.text.strip():
        raise ValueError("字号调整需要选中有文字的文本框。")
    runs = text_run_sizes(shape)
    if [size for _, size in runs] != operation.expected_sizes:
        raise ValueError("文字当前字号与补丁前置条件不符。")
    edits = []
    tree = slide.element.getroottree()
    for (run, old), new in zip(runs, operation.sizes, strict=True):
        if old != new:
            edits.append((tree.getelementpath(run), "font_size", new))
            run.get_or_add_rPr().set("sz", str(new))
    return Change(target=operation.target, field="run_font_sizes", before=operation.expected_sizes, after=operation.sizes), edits


def _move(shape, operation: MoveResize) -> list[Change]:
    if _inspect_shape(shape).bounds_emu != operation.expected_bounds:
        raise ValueError("对象位置或尺寸与补丁前置条件不符")
    changes = []
    for field, new_value in operation.changes().items():
        old_value = getattr(shape, field)
        setattr(shape, field, new_value)
        changes.append(Change(target=operation.target, field=field, before=old_value, after=new_value))
    return changes


def _require_unique_part(part) -> None:
    references = sum(
        rel.target_part is part
        for parent in part.package.iter_parts()
        for rel in parent.rels.values()
        if not rel.is_external
    )
    if references != 1:
        raise ValueError("图表或工作簿被其他对象共享")


def _chart(shape, operation: UpdateChart, sources: SourceIndex, *, generated: bool):
    old_series = _inspect_shape(shape).chart_series
    if old_series is None or old_series != operation.expected_series:
        raise ValueError("原生单系列柱状图与补丁前置条件不符")
    new_series = read_series(sources, operation.binding)
    if new_series.unit != old_series.unit or new_series == old_series:
        raise ValueError("图表更新须保留单位并提供有变化的数据")
    chart = shape.chart
    chart_part = chart.part
    workbook_part = chart_part.chart_workbook.xlsx_part
    if workbook_part is None:
        raise ValueError("找不到图表的嵌入工作簿")
    _require_unique_part(chart_part)
    _require_unique_part(workbook_part)
    if not generated:
        try:
            _verify_workbook(workbook_part.blob, old_series, imported=True)
        except (ValueError, OSError, KeyError, IndexError, BadZipFile, ElementTree.ParseError) as exc:
            raise ValueError("此外部图表的数据表含额外内容、公式或非标准列。请在 PowerPoint 中编辑数据。") from exc
    data = CategoryChartData()
    data.categories = new_series.categories
    data.add_series(new_series.unit, new_series.values)
    chart.replace_data(data)
    return Change(target=operation.target, field="chart_series", before=old_series, after=new_series), (
        chart_part, workbook_part
    )


def _verify_workbook(raw: bytes, series: ChartSeries, *, imported: bool = False) -> None:
    with ZipFile(BytesIO(raw)) as workbook:
        names = workbook.namelist()
        worksheets = [name for name in names if name.startswith("xl/worksheets/")
                      and name.count("/") == 2 and name.endswith(".xml")]
        if len(worksheets) != 1 or any(name.startswith(("xl/externalLinks/", "xl/tables/", "xl/vbaProject", "xl/connections.xml"))
                                       for name in names):
            raise ValueError("工作簿不是独立的单表图表数据。")
        if imported:
            book = ElementTree.fromstring(workbook.read("xl/workbook.xml"))
            if book.find("{*}definedNames") is not None:
                raise ValueError("数据表包含命名区域。")
        shared = []
        if "xl/sharedStrings.xml" in names:
            strings = ElementTree.fromstring(workbook.read("xl/sharedStrings.xml"))
            shared = ["".join(text.text or "" for text in item.findall(".//{*}t")) for item in strings.findall("{*}si")]
        sheet = ElementTree.fromstring(workbook.read(worksheets[0]))
        if sheet.find(".//{*}f") is not None:
            raise ValueError("数据表含公式。")
        cells = {cell.attrib["r"]: cell for cell in sheet.findall(".//{*}c")}

    expected = {"B1": series.unit}
    for row, (category, value) in enumerate(zip(series.categories, series.values, strict=True), 2):
        expected[f"A{row}"] = category
        expected[f"B{row}"] = value
    actual = {}
    for name, cell in cells.items():
        kind = cell.get("t")
        if kind == "inlineStr":
            actual[name] = "".join(text.text or "" for text in cell.findall(".//{*}t"))
            continue
        value = cell.findtext("{*}v")
        if value is not None:
            if kind == "s":
                actual[name] = shared[int(value)]
            else:
                actual[name] = value if kind == "str" else float(value)
    if imported and isinstance(actual.get("A1"), str):
        del actual["A1"]
    if actual != expected:
        raise ValueError("嵌入工作簿与预期数据不一致")


def _authorized(patch: Patch) -> None:
    allowed = set()
    for rule in patch.allowed:
        allowed.update((rule.target.key, field) for field in rule.fields)
    used = set()
    for operation in patch.operations:
        if isinstance(operation, ReplaceText):
            fields = ["text"]
        elif isinstance(operation, SetFont):
            fields = ["font_families"]
        elif isinstance(operation, SetFontSizes):
            fields = ["run_font_sizes"]
        elif isinstance(operation, MoveResize):
            fields = operation.changes()
        else:
            fields = ["chart_series"]
        for field in fields:
            key = (operation.target.key, field)
            if key not in allowed:
                names = {"text": "文字", "chart_series": "图表数据", "font_families": "字体", "run_font_sizes": "字号"}
                name = names.get(field, "位置或尺寸")
                raise ValueError(f"改稿超出授权范围。请选择要改的对象并允许「{name}」修改后重试。")
            if key in used:
                raise ValueError(f"补丁重复写同一字段：{key}")
            used.add(key)


def apply_patch(
    base: Path, patch: Patch, sources: SourceIndex, output: Path, *,
    generated: bool, font_path: Path | None = None, font_index: int = 0,
) -> CheckReport:
    if output.suffix.lower() != ".pptx" or base.resolve() == output.resolve():
        raise ValueError("候选必须是独立的 .pptx 文件")
    _authorized(patch)
    raw = base.read_bytes()
    if sha256(raw).hexdigest() != patch.base_sha256:
        raise ValueError("基准文件摘要与补丁不符")
    deck = Presentation(BytesIO(raw))
    # Presentation.slides renumbers slide parts in memory. Use the original
    # presentation relationships so edits keep names from the source ZIP.
    slide_ids = deck.element.sldIdLst
    slides = [deck.part.related_slide(item.rId) for item in slide_ids] if slide_ids is not None else []
    targets = {(slide.slide_id, shape.shape_id): (slide, shape)
               for slide in slides for shape in slide.shapes}
    before = inspect_deck(BytesIO(raw))
    parts = {}
    workbooks = {}
    external_edits = {}
    changes = []

    for operation in patch.operations:
        if operation.target.key not in targets:
            raise ValueError(f"找不到目标对象：{operation.target.key}")
        slide, shape = targets[operation.target.key]
        external_resize = not generated and isinstance(operation, MoveResize) and (is_embedded_picture(shape) or shape.has_chart)
        if not generated and not (isinstance(operation, (ReplaceText, SetFont, SetFontSizes, UpdateChart)) or external_resize):
            raise ValueError("外部文稿支持文字、字体、顶层内嵌图片和原生图表的指定修改。")
        if isinstance(operation, ReplaceText):
            change, node_path, replacement = _replace(slide, shape, operation, generated)
            changes.append(change)
            part_name = str(slide.part.partname).lstrip("/")
            parts[part_name] = slide.part
            if not generated:
                external_edits.setdefault(part_name, []).append((node_path, "text", replacement))
        elif isinstance(operation, SetFont):
            change, paths = _set_font(slide, shape, operation)
            changes.append(change)
            part_name = str(slide.part.partname).lstrip("/")
            parts[part_name] = slide.part
            if not generated:
                external_edits.setdefault(part_name, []).extend(
                    (path, "font", operation.family) for path in paths
                )
        elif isinstance(operation, SetFontSizes):
            change, edits = _set_font_sizes(slide, shape, operation)
            changes.append(change)
            part_name = str(slide.part.partname).lstrip("/")
            parts[part_name] = slide.part
            if not generated:
                external_edits.setdefault(part_name, []).extend(edits)
        elif isinstance(operation, MoveResize):
            part_name = str(slide.part.partname).lstrip("/")
            if external_resize:
                transform = shape.element.xfrm if shape.has_chart else shape.element.spPr.xfrm
                if transform is None or transform.off is None or transform.ext is None:
                    raise ValueError("对象缺少独立的位置或尺寸属性。请在 PowerPoint 中调整后重新导入。")
                tree = slide.element.getroottree()
                for field, value in operation.changes().items():
                    node, key = {"left": (transform.off, "x"), "top": (transform.off, "y"),
                                 "width": (transform.ext, "cx"), "height": (transform.ext, "cy")}[field]
                    external_edits.setdefault(part_name, []).append((tree.getelementpath(node), key, value))
            changes.extend(_move(shape, operation))
            parts[part_name] = slide.part
        else:
            change, chart_parts = _chart(shape, operation, sources, generated=generated)
            changes.append(change)
            for part in chart_parts:
                parts[str(part.partname).lstrip("/")] = part
            workbooks[str(chart_parts[1].partname).lstrip("/")] = change.after

    with ZipFile(BytesIO(raw)) as original, _pending_output(output) as temporary:
        names = original.namelist()
        if len(set(names)) != len(names) or any(name.startswith("_xmlsignatures/") for name in names):
            raise ValueError("签名文稿或包含重复 ZIP 条目的文稿暂不支持")
        if not parts.keys() <= set(names):
            raise ValueError("编辑需要新建包部件，超出支持范围")
        with ZipFile(temporary, "w") as candidate:
            for info in original.infolist():
                part = parts.get(info.filename)
                candidate.writestr(copy(info), original.read(info.filename) if part is None else part.blob)
        with ZipFile(temporary) as candidate:
            changed_parts = [name for name in names if original.read(name) != candidate.read(name)]
            if not set(changed_parts) <= parts.keys():
                raise ValueError("候选包包含未批准的部件变化")
            for name, approved in external_edits.items():
                _verify_external_slide(original.read(name), candidate.read(name), approved)
            for name, series in workbooks.items():
                _verify_workbook(candidate.read(name), series)
        return check_edit(
            before, inspect_deck(temporary), changes, sorted(changed_parts),
            font_path=font_path if generated or any(isinstance(op, SetFontSizes) for op in patch.operations) else None,
            font_index=font_index, generated=generated,
        )
