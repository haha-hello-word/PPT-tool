"""Load immutable source contents for one generation run."""

import csv
from dataclasses import dataclass
from hashlib import sha256
from io import StringIO
from pathlib import Path

from ppt_agent.schemas import ChartBinding, ChartSeries, SourceRef


@dataclass(frozen=True)
class Source:
    path: Path
    digest: str
    text: str


type SourceIndex = dict[str, Source]


def load_sources(paths: list[Path]) -> SourceIndex:
    index: SourceIndex = {}
    for path in paths:
        if path.suffix.lower() not in {".md", ".txt", ".csv"}:
            raise ValueError(f"不支持的材料格式：{path.name}")
        if path.stem in index:
            raise ValueError(f"材料 ID 重复：{path.stem}")
        raw = path.read_bytes()
        index[path.stem] = Source(path, sha256(raw).hexdigest(), raw.decode("utf-8-sig"))
    return index


def resolve_evidence(index: SourceIndex, reference: SourceRef) -> str:
    source = index.get(reference.material_id)
    if source is None or source.digest != reference.sha256:
        raise ValueError(f"来源与材料快照不符：{reference.material_id}")
    lines = source.text.splitlines()
    if reference.last_line > len(lines):
        raise ValueError(f"来源行号超出范围：{reference.material_id}")
    return "\n".join(lines[reference.first_line - 1:reference.last_line])


def read_series(index: SourceIndex, binding: ChartBinding) -> ChartSeries:
    source = index.get(binding.material_id)
    if source is None or source.path.suffix.lower() != ".csv":
        raise ValueError(f"找不到 CSV 材料：{binding.material_id}")
    reader = csv.reader(StringIO(source.text, newline=""), strict=True)
    categories: list[str] = []
    values: list[float] = []
    try:
        headers = [name.strip() for name in next(reader, [])]
        if not headers or "" in headers or len(set(headers)) != len(headers):
            raise ValueError(f"{source.path.name} 第 1 行：表头缺失、为空或重复")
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
        })
    return contexts
