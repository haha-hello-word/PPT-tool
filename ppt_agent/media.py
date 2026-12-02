"""Search approved domestic images and prepare native PPTX illustrations."""

from contextlib import closing
from dataclasses import dataclass
from hashlib import sha256
from html import unescape
from io import BytesIO
import json
from pathlib import Path
import re
import sqlite3

from PIL import Image, ImageGrab, ImageOps
from pydantic import BaseModel, HttpUrl

from ppt_agent.domestic_search import allowed_url, fetch_image, search

MAX_IMAGE = 12 * 1024 * 1024
MAX_PIXELS = 32_000_000
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp", ".tif", ".tiff"}


class SearchImage(BaseModel):
    title: str
    creator: str
    license: str
    license_url: HttpUrl
    source_url: HttpUrl
    image_url: HttpUrl

    @property
    def credit(self) -> str:
        return " · ".join(piece for piece in (self.creator, self.license, "境内素材") if piece)


@dataclass(frozen=True)
class Illustration:
    png: bytes
    label: str
    credit: str = ""
    source_url: str = ""
    license_url: str = ""


def normalize_image(data: bytes) -> tuple[bytes, tuple[int, int]]:
    if len(data) > MAX_IMAGE:
        raise ValueError("图片超过 12 MB，请先压缩")
    try:
        source_image = Image.open(BytesIO(data))
    except Image.DecompressionBombError as exc:
        raise ValueError("图片分辨率过大") from exc
    with source_image:
        return _png(source_image)


def _png(source):
    if source.width * source.height > MAX_PIXELS:
        raise ValueError("图片分辨率过大")
    picture = ImageOps.exif_transpose(source).convert("RGBA")
    size = picture.size
    picture.thumbnail((1600, 1600), Image.Resampling.LANCZOS)
    output = BytesIO()
    picture.save(output, format="PNG", optimize=True)
    return output.getvalue(), size


def local_illustration(path: Path) -> Illustration:
    with path.open("rb") as stream:
        png, _ = normalize_image(stream.read(MAX_IMAGE + 1))
    return Illustration(png, path.name)


def clipboard_illustration() -> Illustration:
    value = ImageGrab.grabclipboard()
    if isinstance(value, Image.Image):
        with value:
            png, _ = _png(value)
        return Illustration(png, "剪贴板截图")
    if isinstance(value, list):
        images = [Path(path) for path in value if Path(path).suffix.lower() in IMAGE_EXTENSIONS]
        if len(images) == 1:
            return local_illustration(images[0])
        if images:
            raise ValueError("请一次复制一张图片。")
    raise ValueError("剪贴板里没有图片。请先截图或复制图片，然后再粘贴。")


class ImageLibrary:
    def __init__(self, directory: Path):
        self.directory = directory
        self.database = directory / "images.sqlite3"

    def entries(self):
        if not self.database.is_file():
            return []
        with closing(sqlite3.connect(self.database)) as db:
            return db.execute("SELECT id, label FROM images ORDER BY rowid DESC").fetchall()

    def save(self, image: Illustration, name: str) -> str:
        label = (name.strip() or image.label)[:160]
        attribution = (image.credit, image.source_url, image.license_url)
        key = sha256(image.png + json.dumps(attribution, ensure_ascii=False).encode()).hexdigest()
        self.directory.mkdir(parents=True, exist_ok=True)
        with closing(sqlite3.connect(self.database)) as db, db:
            db.execute("""CREATE TABLE IF NOT EXISTS images (
                id TEXT PRIMARY KEY, label TEXT NOT NULL, png BLOB NOT NULL, credit TEXT NOT NULL,
                source_url TEXT NOT NULL, license_url TEXT NOT NULL
            )""")
            db.execute("""INSERT INTO images VALUES (?, ?, ?, ?, ?, ?)
                          ON CONFLICT(id) DO UPDATE SET label = excluded.label""",
                       (key, label, image.png, *attribution))
        return key

    def read(self, key: str) -> Illustration:
        if not self.database.is_file():
            raise ValueError("图片素材库不存在。")
        with closing(sqlite3.connect(self.database)) as db:
            row = db.execute("SELECT png, label, credit, source_url, license_url FROM images WHERE id = ?",
                             (key,)).fetchone()
        if row is None:
            raise ValueError("找不到这张图片素材。")
        return Illustration(*row)


def _plain(value: str) -> str:
    return " ".join(unescape(re.sub(r"<[^>]+>", " ", value)).split())


def search_images(query: str, limit: int = 6) -> list[SearchImage]:
    query = query.strip()
    if not query or len(query) > 150 or not 1 <= limit <= 8:
        raise ValueError("输入 1 至 150 字的图片关键词，结果数须为 1 至 8")
    results = []
    for item in search(query, "image"):
        source = item.get("source_url") or item.get("url")
        address = item.get("image_url") or item.get("image")
        license_url = item.get("license_url")
        license_name = _plain(str(item.get("license") or ""))
        author = _plain(str(item.get("creator") or item.get("author") or ""))
        reusable = re.fullmatch(r"(?:CC BY(?:-SA)? [0-9].[0-9]|CC0(?: 1.0)?|Public domain|公有领域|可转载)", license_name)
        if not reusable or ("BY" in license_name and not author):
            continue
        if not all(map(allowed_url, (source, address, license_url))):
            continue
        results.append(SearchImage(title=_plain(str(item.get("title") or "图片"))[:120], creator=author,
                                   license=license_name, source_url=source, image_url=address, license_url=license_url))
        if len(results) == limit:
            break
    return results


def fetch_illustration(result: SearchImage) -> Illustration:
    if not all(allowed_url(str(url)) for url in (result.image_url, result.source_url, result.license_url)):
        raise ValueError("图片或许可来源超出境内站点白名单")
    data = fetch_image(str(result.image_url), MAX_IMAGE)
    pixels, _ = normalize_image(data)
    return Illustration(pixels, result.title, result.credit, str(result.source_url), str(result.license_url))
