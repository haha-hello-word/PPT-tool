"""Local, content-addressed library of PowerPoint template files."""

from contextlib import closing
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path
import re
import sqlite3
from tempfile import NamedTemporaryFile
from zipfile import BadZipFile, ZipFile

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

from ppt_agent.planner import ApiPlanner, PlanningError
from ppt_agent.schemas import TemplateRanking

PRESENTATION_TYPE = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
TEMPLATE_TYPE = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"


def open_template(raw: bytes):
    try:
        with ZipFile(BytesIO(raw)) as source:
            names = source.namelist()
            if len(names) != len(set(names)) or any(
                name.startswith("_xmlsignatures/") or name.lower().endswith("vbaproject.bin") for name in names
            ):
                raise ValueError("请选择普通、无宏并且未签名的 PPTX 或 POTX 模板")
            types = source.read("[Content_Types].xml")
            if TEMPLATE_TYPE in types:
                result = BytesIO()
                with ZipFile(result, "w") as target:
                    for name in names:
                        content = types.replace(TEMPLATE_TYPE, PRESENTATION_TYPE) if name == "[Content_Types].xml" else source.read(name)
                        target.writestr(name, content)
                raw = result.getvalue()
    except (BadZipFile, KeyError) as exc:
        raise ValueError("文件不是可读取的 PowerPoint 模板") from exc
    try:
        return Presentation(BytesIO(raw))
    except (ValueError, KeyError) as exc:
        raise ValueError(f"无法打开 PowerPoint 模板：{exc}") from exc


@dataclass(frozen=True)
class Template:
    id: str
    name: str
    filename: str
    master_count: int
    layouts: tuple[str, ...]
    keywords: str

    def model_info(self) -> dict:
        return {"id": self.id, "name": self.name, "layouts": self.layouts, "keywords": self.keywords[:600]}


def _tokens(text: str) -> set[str]:
    lower = text.casefold()
    return set(re.findall(r"[a-z0-9]+|[\u3400-\u9fff]", lower)) | set(
        re.findall(r"(?=([\u3400-\u9fff]{2}))", lower)
    )


class TemplateLibrary:
    def __init__(self, root: Path):
        self.root = root.resolve()
        self.assets = self.root / "files"
        self.assets.mkdir(parents=True, exist_ok=True)
        self.database = self.root / "template-catalog.sqlite3"
        with closing(sqlite3.connect(self.database)) as db, db:
            db.execute("""
                CREATE TABLE IF NOT EXISTS templates (
                    id TEXT PRIMARY KEY, name TEXT NOT NULL, filename TEXT NOT NULL,
                    master_count INTEGER NOT NULL, layouts TEXT NOT NULL, keywords TEXT NOT NULL
                )
            """)

    def import_file(self, path: Path, keywords: str = "") -> Template:
        if path.suffix.lower() not in {".pptx", ".potx"}:
            raise ValueError("模板库支持 .pptx 和 .potx")
        raw = path.read_bytes()
        digest = sha256(raw).hexdigest()
        with closing(sqlite3.connect(self.database)) as db, db:
            db.execute("BEGIN IMMEDIATE")
            old = db.execute("SELECT * FROM templates WHERE id = ?", (digest,)).fetchone()
            if old:
                known = self._entry(old)
                target = self.assets / known.filename
                if not target.is_file() or sha256(target.read_bytes()).hexdigest() != digest:
                    self._write_asset(target, raw)
                merged = " ".join(dict.fromkeys((known.keywords + " " + keywords).split()))
                if merged != known.keywords:
                    db.execute("UPDATE templates SET keywords = ? WHERE id = ?", (merged, digest))
                return self._entry((*old[:5], merged))
            deck = open_template(raw)
            layouts = tuple(dict.fromkeys(
                layout.name for master in deck.slide_masters for layout in master.slide_layouts
            ))
            titles = []
            for slide in list(deck.slides)[:8]:
                shape = slide.shapes.title
                if shape is not None and shape.text.strip():
                    titles.append(shape.text.strip()[:90])
            keywords = " ".join([keywords.strip(), *titles]).strip()
            filename = f"{digest}{path.suffix.lower()}"
            self._write_asset(self.assets / filename, raw)
            db.execute("INSERT INTO templates VALUES (?, ?, ?, ?, ?, ?)", (
                digest, path.stem, filename, len(deck.slide_masters), json.dumps(layouts, ensure_ascii=False), keywords,
            ))
            return Template(digest, path.stem, filename, len(deck.slide_masters), layouts, keywords)

    def _write_asset(self, target: Path, raw: bytes) -> None:
        with NamedTemporaryFile(dir=self.assets, delete=False) as file:
            temporary = Path(file.name)
        try:
            temporary.write_bytes(raw)
            os.replace(temporary, target)
        finally:
            temporary.unlink(missing_ok=True)

    @staticmethod
    def _entry(row) -> Template:
        key, name, filename, masters, layouts, keywords = row
        return Template(key, name, filename, masters, tuple(json.loads(layouts)), keywords)

    def search(
        self, query: str, *, planner: ApiPlanner | None = None, context: str = "", online_failure=None,
    ) -> list[Template]:
        terms = _tokens(query)
        with closing(sqlite3.connect(self.database)) as db:
            entries = [self._entry(row) for row in db.execute("SELECT * FROM templates ORDER BY name, id")]

        def score(entry):
            title = sum(len(word) for word in terms & _tokens(entry.name))
            detail = sum(len(word) for word in terms & _tokens(entry.keywords + " " + " ".join(entry.layouts)))
            return 3 * title + detail

        entries = sorted(entries, key=score, reverse=True)
        if planner is None or not query.strip() or len(entries) < 2:
            return entries
        candidates = entries[:12]
        lookup = {entry.id: entry for entry in candidates}
        try:
            ranked = planner.ask(
                "rank_templates",
                "根据关键词和大纲考虑主题、受众及所需版式。仅按匹配度排序输入的模板 ID，不生成新模板。",
                {"query": query, "outline": context, "candidates": [entry.model_info() for entry in candidates]},
                TemplateRanking,
            )
            if not ranked.ids or not set(ranked.ids) <= lookup.keys():
                raise PlanningError("模型返回了不在本地候选中的模板")
        except PlanningError as exc:
            if online_failure is not None:
                online_failure(str(exc))
            return entries
        ranked_ids = list(dict.fromkeys(ranked.ids))
        return [lookup[key] for key in ranked_ids] + [entry for entry in entries if entry.id not in ranked_ids]

    def asset(self, entry: Template) -> Path:
        file = self.assets / entry.filename
        if file.parent != self.assets or not file.is_file():
            raise ValueError("模板文件已移动，请在当前模板库中重新导入")
        return file

    def read(self, entry: Template) -> bytes:
        raw = self.asset(entry).read_bytes()
        if sha256(raw).hexdigest() != entry.id:
            raise ValueError("模板文件已被修改，请重新导入该模板")
        return raw


TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE}
BODY_TYPES = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.VERTICAL_BODY}


def select_layout(deck, role: str, has_picture: bool):
    def score(layout):
        placeholders = [shape.placeholder_format.type for shape in layout.placeholders]
        text = sum(kind in BODY_TYPES for kind in placeholders)
        title = int(any(kind in TITLE_TYPES for kind in placeholders))
        pictures = placeholders.count(PP_PLACEHOLDER.PICTURE)
        charts = placeholders.count(PP_PLACEHOLDER.CHART)
        if role == "cover":
            return title * 10 + (8 if PP_PLACEHOLDER.CENTER_TITLE in placeholders else 0) + (
                5 if PP_PLACEHOLDER.SUBTITLE in placeholders else 0
            ) + 4 * pictures * has_picture
        if role == "column_chart":
            return title * 10 + 8 * charts + min(text, 1) + 2 * pictures * has_picture
        target_columns = 2 if role == "two_columns" else 1
        return title * 10 + (8 - 3 * abs(text - target_columns)) + 4 * pictures * has_picture - 4 * charts

    return max((layout for master in deck.slide_masters for layout in master.slide_layouts), key=score)


def clear_example_slides(deck) -> None:
    # Remove the sample pages from the output copy; the imported masters and layouts stay attached.
    slid_ids = deck.slides._sldIdLst
    for slide in list(slid_ids):
        deck.part.drop_rel(slide.rId)
        slid_ids.remove(slide)
