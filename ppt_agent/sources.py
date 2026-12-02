"""Load immutable source contents for one generation run."""

import csv
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO, StringIO
from pathlib import Path

from ppt_agent.media import IMAGE_EXTENSIONS, Illustration, normalize_image
from ppt_agent.schemas import ChartBinding, ChartSeries, SourceRef


@dataclass(frozen=True)
class Source:
    path: Path
    digest: str
    text: str
    illustration: Illustration | None = None
    source_url: str | None = None


type SourceIndex = dict[str, Source]


TEXT_EXTENSIONS = {".md", ".txt", ".csv", ".docx", ".pdf", ".pptx"}
SOURCE_EXTENSIONS = TEXT_EXTENSIONS | IMAGE_EXTENSIONS
SOURCE_FILETYPES = (
    ("课程材料及图片", tuple("*" + ext for ext in sorted(SOURCE_EXTENSIONS))),
    ("PowerPoint 文稿", "*.pptx"),
    ("所有文件", "*"),
)


def pptx_page_counts(paths):
    from pptx import Presentation

    counts = []
    for path in paths:
        if path.suffix.lower() == ".pptx":
            try:
                counts.append((path.name, len(Presentation(path).slides)))
            except Exception as exc:
                raise ValueError(f"无法统计「{path.name}」的幻灯片页数。") from exc
    return counts


def _presentation_lines(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _presentation_lines(shape.shapes)
        elif shape.has_text_frame and shape.text_frame.text.strip():
            yield shape.text_frame.text
        elif shape.has_table:
            for row in shape.table.rows:
                cells = [cell.text for cell in row.cells if not cell.is_spanned]
                if any(cell.strip() for cell in cells):
                    yield " | ".join(cells)


def _extract_text(raw: bytes, suffix: str) -> str:
    if suffix == ".docx":
        from docx import Document
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        document = Document(BytesIO(raw))
        lines = []
        for item in document.iter_inner_content():
            if isinstance(item, Paragraph) and item.text.strip():
                lines.append(item.text)
            elif isinstance(item, Table):
                lines.extend(" | ".join(cell.text for cell in row.cells) for row in item.rows)
        return "\n".join(lines)
    if suffix == ".pdf":
        from pypdf import PdfReader

        reader = PdfReader(BytesIO(raw))
        pages = [(number, page.extract_text() or "") for number, page in enumerate(reader.pages, 1)]
        if not any(text.strip() for _, text in pages):
            raise ValueError("PDF 没有可提取文字。请先 OCR，或另行提供文字材料")
        return "\n".join(f"[PDF 第 {number} 页]\n{text}" for number, text in pages)
    if suffix == ".pptx":
        from pptx import Presentation
        from zipfile import BadZipFile

        try:
            deck = Presentation(BytesIO(raw))
        except (BadZipFile, ValueError, KeyError) as exc:
            raise ValueError("请用 PowerPoint 或 WPS 另存为标准 .pptx 后重新选择") from exc
        pages = [(i, list(_presentation_lines(slide.shapes))) for i, slide in enumerate(deck.slides, 1)]
        if not any(lines for _, lines in pages):
            raise ValueError("PPTX 未找到可提取文字。纯图片页面可先导出为图片或提取文字后作为材料")
        return "\n".join(f"[原 PPT 第 {i} 页]\n" + "\n".join(lines) for i, lines in pages if lines)
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw.decode("gb18030")


def load_sources(paths: list[Path]) -> SourceIndex:
    index: SourceIndex = {}
    for path in paths:
        suffix = path.suffix.lower()
        if suffix not in SOURCE_EXTENSIONS:
            raise ValueError(f"不支持的材料格式：{path.name}")
        if path.stem in index:
            raise ValueError(f"材料 ID 重复：{path.stem}")
        try:
            raw = path.read_bytes()
            illustration = None
            if suffix in IMAGE_EXTENSIONS:
                pixels, (width, height) = normalize_image(raw)
                illustration = Illustration(pixels, path.name)
                text = f"用户提供图片：{path.name}（{width} × {height}）"
            else:
                text = _extract_text(raw, suffix)
        except Exception as exc:
            raise ValueError(f"无法读取 {path.name}：{exc}") from exc
        index[path.stem] = Source(path, sha256(raw).hexdigest(), text, illustration)
    return index


def resolve_evidence(index: SourceIndex, reference: SourceRef) -> str:
    source = index.get(reference.material_id)
    if source is None or source.digest != reference.sha256:
        raise ValueError(f"来源与材料快照不符：{reference.material_id}")
    lines = source.text.splitlines()
    if reference.last_line > len(lines):
        raise ValueError(f"来源行号超出范围：{reference.material_id}")
    return "\n".join(lines[reference.first_line - 1:reference.last_line])


def _csv_header(reader, source):
    headers = [name.strip() for name in next(reader, [])]
    if not headers or "" in headers or len(set(headers)) != len(headers):
        raise ValueError(f"{source.path.name} 第 1 行：表头缺失、为空或重复")
    return headers


def csv_columns(source: Source) -> list[str]:
    try:
        return _csv_header(csv.reader(StringIO(source.text, newline=""), strict=True), source)
    except csv.Error as exc:
        raise ValueError(f"{source.path.name} 的 CSV 表头格式无效") from exc


def read_series(index: SourceIndex, binding: ChartBinding) -> ChartSeries:
    source = index.get(binding.material_id)
    if source is None or source.path.suffix.lower() != ".csv":
        raise ValueError(f"找不到 CSV 材料：{binding.material_id}")
    reader = csv.reader(StringIO(source.text, newline=""), strict=True)
    categories: list[str] = []
    values: list[float] = []
    try:
        headers = _csv_header(reader, source)
        for column in (binding.category_column, binding.value_column):
            if column not in headers:
                raise ValueError(f"{source.path.name} 第 1 行：缺少列 {column}")
        category_index = headers.index(binding.category_column)
        value_index = headers.index(binding.value_column)
        for row in reader:
            if len(row) != len(headers):
                raise ValueError(f"{source.path.name} 第 {reader.line_num} 行：列数与表头不符")
            category = row[category_index].strip()
            value_text = row[value_index].strip()
            if not category or not value_text:
                raise ValueError(f"{source.path.name} 第 {reader.line_num} 行：类别或数值为空")
            try:
                value = float(value_text)
            except ValueError as exc:
                raise ValueError(f"{source.path.name} 第 {reader.line_num} 行：数值无效") from exc
            if not -float("inf") < value < float("inf"):
                raise ValueError(f"{source.path.name} 第 {reader.line_num} 行：数值必须有限")
            categories.append(category)
            values.append(value)
    except csv.Error as exc:
        raise ValueError(f"{source.path.name} 第 {reader.line_num} 行：CSV 格式无效") from exc
    if not categories:
        raise ValueError(f"{source.path.name} 第 2 行起缺少数据")
    return ChartSeries(categories=categories, values=values, unit=binding.unit)


def planning_context(index: SourceIndex, *, max_chars: int = 24_000) -> list[dict]:
    """Provide bounded text excerpts and complete keys for referring to local materials."""
    remaining = max_chars
    contexts = []
    allocation = max_chars // max(1, len(index))
    for material_id, source in index.items():
        lines = []
        used = 0
        for number, line in enumerate(source.text.splitlines(), 1):
            budget = min(remaining, allocation) - used
            if budget < 1:
                break
            excerpt = line[:budget]
            lines.append({"line": number, "text": excerpt})
            used += max(1, len(excerpt))
        remaining -= used
        contexts.append({
            "material_id": material_id, "sha256": source.digest, "format": source.path.suffix.lower(),
            "lines": lines, "total_lines": len(source.text.splitlines()),
            **({"source_url": source.source_url} if source.source_url else {}),
        })
    return contexts
