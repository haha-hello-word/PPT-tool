"""Index local PowerPoint templates, including files already in the workspace."""

from contextlib import closing
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path, PurePosixPath
import re
import sqlite3
from tempfile import NamedTemporaryFile
from zipfile import BadZipFile, ZipFile

from lxml.etree import XMLSyntaxError
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

from ppt_agent.planner import ApiPlanner, PlanningError
from ppt_agent.schemas import TemplateRanking

PRESENTATION_TYPE = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
TEMPLATE_TYPE = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
TEMPLATE_EXTENSIONS = {".pptx", ".potx"}
STYLE_KEYWORDS = {
    "卡通校园": ("卡通", "开学", "校园", "课件", "教学", "插画", "教育"),
    "人物演讲": ("雷军", "人物", "演讲", "路演", "竞选", "自我介绍"),
    "学术答辩": ("学术", "答辩", "论文", "科研", "实验", "研究"),
    "商务汇报": ("商务", "汇报", "商业计划", "融资", "工作总结", "运营", "财务", "品牌"),
    "科技产品": ("科技", "产品", "蓝色科技", "人工智能", "工程", "数字化"),
}
STYLE_MARK = "[风格:{}]"


def template_style(name: str, keywords: str = "") -> str:
    for label in STYLE_KEYWORDS:
        if STYLE_MARK.format(label) in keywords:
            return label
    value = name + " " + keywords
    matches = {label: sum(len(word) for word in words if word in value) for label, words in STYLE_KEYWORDS.items()}
    best = max(matches, key=matches.get)
    return best if matches[best] else "未分类"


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
        deck = Presentation(BytesIO(raw))
        if not any(master.slide_layouts for master in deck.slide_masters):
            raise ValueError("模板缺少可用的幻灯片版式")
        return deck
    except (BadZipFile, ValueError, KeyError, XMLSyntaxError) as exc:
        raise ValueError(f"无法打开 PowerPoint 模板：{exc}") from exc


@dataclass(frozen=True)
class Template:
    id: str
    name: str
    filename: str
    master_count: int
    layouts: tuple[str, ...]
    keywords: str
    source_path: str = ""

    @property
    def style(self) -> str:
        return template_style(self.name, self.keywords)

    def model_info(self) -> dict:
        return {"id": self.id, "name": self.name, "layouts": self.layouts, "keywords": self.keywords[:600],
                "style": self.style}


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
            db.execute("BEGIN IMMEDIATE")
            db.execute("""
                CREATE TABLE IF NOT EXISTS templates (
                    id TEXT PRIMARY KEY, name TEXT NOT NULL, filename TEXT NOT NULL,
                    master_count INTEGER NOT NULL, layouts TEXT NOT NULL, keywords TEXT NOT NULL,
                    source_path TEXT NOT NULL DEFAULT ''
                )
            """)
            if "source_path" not in {column[1] for column in db.execute("PRAGMA table_info(templates)")}:
                db.execute("ALTER TABLE templates ADD COLUMN source_path TEXT NOT NULL DEFAULT ''")

    def import_file(self, path: Path, keywords: str = "") -> Template:
        return self._register(path, keywords)

    def import_archive(self, path: Path, keywords: str = "") -> tuple[list[Template], list[str]]:
        entries, errors = [], []
        try:
            with ZipFile(path) as archive:
                for item in archive.infolist():
                    member = PurePosixPath(item.filename.replace("\\", "/"))
                    if (item.is_dir() or member.suffix.lower() not in TEMPLATE_EXTENSIONS
                        or member.name.startswith(("~$", "._")) or "__MACOSX" in member.parts):
                        continue
                    tokens = " ".join([keywords, *member.parent.parts]).strip()
                    try:
                        entries.append(self._register_bytes(Path(member.name), archive.read(item), tokens))
                    except (OSError, ValueError, BadZipFile, RuntimeError, NotImplementedError) as exc:
                        errors.append(f"{member.name}：{exc}")
        except BadZipFile as exc:
            raise ValueError("请选择可解压的 ZIP 模板包") from exc
        return entries, errors

    def scan(self) -> tuple[int, list[str]]:
        """Discover files in place, leaving managed copies and PowerPoint lock files alone."""
        indexed = 0
        errors = []
        for directory, folders, names in os.walk(self.root, onerror=lambda error: errors.append(str(error))):
            folder = Path(directory)
            folders[:] = sorted(name for name in folders
                                if folder / name != self.assets and not (folder / name).is_junction())
            for name in sorted(names):
                path = folder / name
                if name.startswith("~$") or path.suffix.lower() not in TEMPLATE_EXTENSIONS or path.is_symlink():
                    continue
                try:
                    self._register(path, "", path.relative_to(self.root).as_posix())
                    indexed += 1
                except (OSError, ValueError, KeyError, XMLSyntaxError) as exc:
                    errors.append(f"{path.relative_to(self.root)}：{exc}")
        return indexed, errors

    def _register(self, path: Path, keywords: str, source_path: str = "") -> Template:
        if path.suffix.lower() not in TEMPLATE_EXTENSIONS:
            raise ValueError("模板库支持 .pptx 和 .potx")
        return self._register_bytes(path, path.read_bytes(), keywords, source_path)

    def _register_bytes(self, path: Path, raw: bytes, keywords: str, source_path: str = "") -> Template:
        digest = sha256(raw).hexdigest()
        with closing(sqlite3.connect(self.database)) as db, db:
            db.execute("BEGIN IMMEDIATE")
            if source_path:
                db.execute("DELETE FROM templates WHERE source_path = ? AND id != ?", (source_path, digest))
            old = db.execute("SELECT * FROM templates WHERE id = ?", (digest,)).fetchone()
            if old:
                known = self._entry(old)
                if not source_path:
                    target = self.assets / known.filename
                    if not target.is_file() or sha256(target.read_bytes()).hexdigest() != digest:
                        self._write_asset(target, raw)
                elif self._asset_path(known).is_file():
                    source_path = known.source_path
                previous = known.keywords
                if any(STYLE_MARK.format(label) in keywords for label in STYLE_KEYWORDS):
                    previous = re.sub(r"\[风格:[^\]]+\]", "", previous)
                merged = " ".join(dict.fromkeys((previous + " " + keywords).split()))
                if (merged, source_path) != (known.keywords, known.source_path):
                    db.execute("UPDATE templates SET keywords = ?, source_path = ? WHERE id = ?",
                               (merged, source_path, digest))
                return self._entry((*old[:5], merged, source_path))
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
            if not source_path:
                self._write_asset(self.assets / filename, raw)
            db.execute("INSERT INTO templates VALUES (?, ?, ?, ?, ?, ?, ?)", (
                digest, path.stem, filename, len(deck.slide_masters), json.dumps(layouts, ensure_ascii=False),
                keywords, source_path,
            ))
            return Template(digest, path.stem, filename, len(deck.slide_masters), layouts, keywords, source_path)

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
        key, name, filename, masters, layouts, keywords, source_path = row
        return Template(key, name, filename, masters, tuple(json.loads(layouts)), keywords, source_path)

    def search(
        self, query: str, *, planner: ApiPlanner | None = None, context: str = "", online_failure=None,
        style: str | None = None,
    ) -> list[Template]:
        terms = _tokens(query)
        with closing(sqlite3.connect(self.database)) as db:
            entries = [self._entry(row) for row in db.execute("SELECT * FROM templates ORDER BY name, id")]
        entries = [entry for entry in entries if self._asset_path(entry).is_file() and (not style or entry.style == style)]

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

    def _asset_path(self, entry: Template) -> Path:
        root = self.root if entry.source_path else self.assets
        return root / (entry.source_path or entry.filename)

    def asset(self, entry: Template) -> Path:
        file = self._asset_path(entry).resolve()
        if not file.is_relative_to(self.root) or not file.is_file():
            raise ValueError("模板文件已移动，请重新扫描工作区或导入模板")
        return file

    def read(self, entry: Template) -> bytes:
        raw = self.asset(entry).read_bytes()
        if sha256(raw).hexdigest() != entry.id:
            raise ValueError("模板文件已被修改，请重新扫描或导入后再选择模板")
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


def clear_example_slides(deck, count: int) -> None:
    # Remove the source pages after copying their reusable artwork and relationships.
    if not count:
        return
    slid_ids = deck.slides._sldIdLst
    for slide in list(slid_ids)[:count]:
        deck.part.drop_rel(slide.rId)
        slid_ids.remove(slide)
    for index in deck.element.xpath("./p:custShowLst | ./p:extLst/p:ext/*[local-name()='sectionLst']"):
        index.getparent().remove(index)
