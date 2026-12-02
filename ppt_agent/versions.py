"""SQLite version history backed by immutable PPTX files."""

from contextlib import closing, contextmanager
from dataclasses import dataclass
from hashlib import file_digest
import os
from pathlib import Path
import shutil
import sqlite3
from uuid import uuid4

from pydantic import TypeAdapter

from ppt_agent.schemas import CandidateRevision, CheckReport, Patch, PictureInsertion, TemplateApplication

CandidatePatch = TypeAdapter(Patch | TemplateApplication | PictureInsertion | CandidateRevision)


@dataclass(frozen=True)
class Version:
    version_id: str
    parent_id: str | None
    sha256: str
    path: Path


def digest(path: Path) -> str:
    with path.open("rb") as stream:
        return file_digest(stream, "sha256").hexdigest()


class ExistingProjectError(ValueError):
    pass


class VersionStore:
    def __init__(self, root: Path):
        self.root = root.resolve()
        self.database = self.root / "project.sqlite3"
        if not self.database.is_file():
            raise ValueError(f"找不到已初始化的项目：{root}")

    @classmethod
    def initialize(cls, root: Path, source: Path, *, generated: bool) -> "VersionStore":
        root.mkdir(parents=True, exist_ok=True)
        database = root / "project.sqlite3"
        try:
            with database.open("xb"):
                pass
        except FileExistsError as exc:
            raise ExistingProjectError(f"该目录已经有一个项目：{root}。请选择新目录或打开已有项目。") from exc
        try:
            versions = root / "versions"
            candidates = root / "candidates"
            versions.mkdir(exist_ok=True)
            candidates.mkdir(exist_ok=True)
            version_id = uuid4().hex
            path = versions / f"{version_id}.pptx"
            shutil.copyfile(source, path)
            with closing(sqlite3.connect(database)) as db, db:
                db.executescript("""
                    CREATE TABLE project (active_id TEXT NOT NULL, generated INTEGER NOT NULL);
                    CREATE TABLE versions (id TEXT PRIMARY KEY, parent_id TEXT, sha256 TEXT NOT NULL);
                    CREATE TABLE candidates (
                        id TEXT PRIMARY KEY, base_id TEXT NOT NULL, sha256 TEXT NOT NULL,
                        report TEXT NOT NULL, patch TEXT NOT NULL, state TEXT NOT NULL
                    );
                """)
                db.execute("INSERT INTO versions VALUES (?, NULL, ?)", (version_id, digest(path)))
                db.execute("INSERT INTO project VALUES (?, ?)", (version_id, generated))
        except BaseException:
            database.unlink(missing_ok=True)
            if "path" in locals():
                path.unlink(missing_ok=True)
            raise
        return cls(root)

    @contextmanager
    def _db(self, *, write: bool = False):
        with closing(sqlite3.connect(self.database)) as db, db:
            db.row_factory = sqlite3.Row
            if write:
                db.execute("BEGIN IMMEDIATE")
            yield db

    def _version(self, db, version_id: str) -> Version:
        row = db.execute("SELECT * FROM versions WHERE id = ?", (version_id,)).fetchone()
        if row is None:
            raise ValueError(f"找不到版本：{version_id}")
        return Version(row["id"], row["parent_id"], row["sha256"], self._version_path(row["id"]))

    def _version_path(self, version_id: str) -> Path:
        return self.root / "versions" / f"{version_id}.pptx"

    @staticmethod
    def _project(db):
        return db.execute("SELECT active_id, generated FROM project").fetchone()

    def active(self) -> tuple[Version, bool]:
        with self._db() as db:
            project = self._project(db)
            return self._version(db, project["active_id"]), bool(project["generated"])

    def stage(self, patch: Patch | TemplateApplication | PictureInsertion | CandidateRevision, candidate: Path,
              report: CheckReport,
              *, replaces: str | None = None) -> str:
        run_id = uuid4().hex
        destination = self.root / "candidates" / f"{run_id}.pptx"
        try:
            with self._db(write=True) as db:
                if self._project(db)["active_id"] != patch.base_version_id:
                    raise ValueError("活动版本已经变化，请重新生成补丁")
                if replaces:
                    previous = self._candidate(db, replaces)
                    if previous["state"] != "pending" or previous["base_id"] != patch.base_version_id:
                        raise ValueError("原候选已变化，请重新打开候选后拖动。")
                shutil.copyfile(candidate, destination)
                db.execute("INSERT INTO candidates VALUES (?, ?, ?, ?, ?, 'pending')", (
                    run_id, patch.base_version_id, digest(destination), report.model_dump_json(), patch.model_dump_json(),
                ))
                if replaces:
                    db.execute("UPDATE candidates SET state = 'discarded' WHERE id = ?", (replaces,))
        except BaseException:
            destination.unlink(missing_ok=True)
            raise
        return run_id

    def pending_file(self, run_id: str) -> tuple[Path, dict]:
        with self._db() as db:
            row = self._candidate(db, run_id)
            if row["state"] != "pending" or row["base_id"] != self._project(db)["active_id"]:
                raise ValueError("候选版本已变化，请重新打开当前文稿。")
            path = self.root / "candidates" / f"{run_id}.pptx"
            if not path.exists():
                path = self._version_path(run_id)
            return path, dict(row)

    def _candidate(self, db, run_id: str):
        row = db.execute("SELECT * FROM candidates WHERE id = ?", (run_id,)).fetchone()
        if row is None:
            raise ValueError(f"找不到候选：{run_id}")
        return row

    def confirm(self, run_id: str) -> Version:
        with self._db(write=True) as db:
            candidate = self._candidate(db, run_id)
            if candidate["state"] == "confirmed":
                return self._version(db, run_id)
            if candidate["state"] != "pending":
                raise ValueError("候选已经放弃")
            if self._project(db)["active_id"] != candidate["base_id"]:
                raise ValueError("活动版本已经变化，旧候选无法提交")
            source = self.root / "candidates" / f"{run_id}.pptx"
            destination = self._version_path(run_id)
            # A prior process can have moved the file before the database transaction completed.
            pending = source if source.exists() else destination
            if digest(pending) != candidate["sha256"]:
                raise ValueError("候选摘要发生变化")
            if pending == source:
                os.replace(source, destination)
            db.execute("INSERT INTO versions VALUES (?, ?, ?)", (run_id, candidate["base_id"], candidate["sha256"]))
            db.execute("UPDATE project SET active_id = ?", (run_id,))
            db.execute("UPDATE candidates SET state = 'confirmed' WHERE id = ?", (run_id,))
            return self._version(db, run_id)

    def discard(self, run_id: str) -> None:
        with self._db(write=True) as db:
            candidate = self._candidate(db, run_id)
            if candidate["state"] == "confirmed":
                raise ValueError("候选已经确认，可使用撤销")
            db.execute("UPDATE candidates SET state = 'discarded' WHERE id = ?", (run_id,))

    def checkout(self, version_id: str | None = None) -> Version:
        with self._db(write=True) as db:
            if version_id is None:
                active = self._version(db, self._project(db)["active_id"])
                version_id = active.parent_id
                if version_id is None:
                    raise ValueError("当前版本没有父版本")
            version = self._version(db, version_id)
            if digest(version.path) != version.sha256:
                raise ValueError("历史文件摘要发生变化")
            db.execute("UPDATE project SET active_id = ?", (version_id,))
            return version

    def status(self) -> dict:
        with self._db() as db:
            db.execute("BEGIN")
            project = self._project(db)
            return {
                "active_id": project["active_id"], "generated": bool(project["generated"]),
                "versions": [dict(row) for row in db.execute("SELECT * FROM versions ORDER BY rowid")],
                "candidates": [
                    {
                        **dict(row),
                        "report": CheckReport.model_validate_json(row["report"]).model_dump(mode="json"),
                        "patch": CandidatePatch.validate_json(row["patch"]).model_dump(mode="json"),
                    }
                    for row in db.execute("SELECT * FROM candidates ORDER BY rowid")
                ],
            }
