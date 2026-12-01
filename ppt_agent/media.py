"""Search reusable Wikimedia images and prepare native PPTX illustrations."""

from dataclasses import dataclass
from html import unescape
from io import BytesIO
import json
import re
from urllib.parse import urlencode, urlsplit
from urllib.request import Request, urlopen

from PIL import Image, ImageOps
from pydantic import BaseModel, HttpUrl

COMMONS_API = "https://commons.wikimedia.org/w/api.php"
HEADERS = {"User-Agent": "CoursePPTAgent/0.2 (user-requested educational slide images)"}
MAX_IMAGE = 12 * 1024 * 1024
MAX_PIXELS = 32_000_000
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp", ".tif", ".tiff"}


class SearchImage(BaseModel):
    title: str
    creator: str
    license: str
    license_url: HttpUrl | None = None
    source_url: HttpUrl
    image_url: HttpUrl
    provider: str = "Wikimedia Commons"

    @property
    def credit(self) -> str:
        return " · ".join(dict.fromkeys(piece for piece in (self.creator, self.license, self.provider) if piece))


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
    with source_image as source:
        if source.width * source.height > MAX_PIXELS:
            raise ValueError("图片分辨率过大")
        picture = ImageOps.exif_transpose(source).convert("RGBA")
        size = picture.size
        picture.thumbnail((1600, 1600))
        output = BytesIO()
        picture.save(output, format="PNG", optimize=True)
    return output.getvalue(), size


def _plain(value: str) -> str:
    return " ".join(unescape(re.sub(r"<[^>]+>", " ", value)).split())


def _https(url: str, host: str) -> bool:
    parsed = urlsplit(url)
    return parsed.scheme == "https" and parsed.hostname == host and parsed.username is None


def _wikimedia_file(url: str) -> bool:
    return any(_https(url, host) for host in ("upload.wikimedia.org", "thumb.wikimedia.org"))


def search_images(query: str, limit: int = 6) -> list[SearchImage]:
    query = query.strip()
    if not query or len(query) > 150 or not 1 <= limit <= 8:
        raise ValueError("输入 1 至 150 字的图片关键词，结果数须为 1 至 8")
    query_url = urlencode({
        "action": "query", "format": "json", "formatversion": 2,
        "generator": "search", "gsrnamespace": 6, "gsrsearch": query + " filetype:bitmap",
        "gsrlimit": min(limit * 3, 24), "prop": "imageinfo",
        "iiprop": "url|size|mime|extmetadata", "iiurlwidth": 500,
        "iiextmetadatafilter": "Artist|LicenseShortName|LicenseUrl",
    })
    with urlopen(Request(f"{COMMONS_API}?{query_url}", headers=HEADERS), timeout=12) as response:
        data = json.load(response)
    if "error" in data:
        raise ValueError(data["error"].get("info", "Wikimedia Commons 搜索失败"))
    results = []
    for page in sorted(data.get("query", {}).get("pages", []), key=lambda entry: entry.get("index", 0)):
        infos = page.get("imageinfo", [])
        if not infos:
            continue
        info = infos[0]
        metadata = info.get("extmetadata", {})
        credit = {key: _plain(value.get("value", "")) for key, value in metadata.items()}
        license_name = credit.get("LicenseShortName", "")
        license_url = credit.get("LicenseUrl", "")
        if license_name == "Public domain" and not license_url:
            license_url = "https://creativecommons.org/publicdomain/mark/1.0/"
        if not re.fullmatch(r"(?:CC BY(?:-SA)? \d\.\d|CC0(?: 1\.0)?|Public domain)", license_name):
            continue
        if not _https(license_url, "creativecommons.org"):
            continue
        artist = credit.get("Artist", "")
        if license_name.startswith("CC BY") and not artist:
            continue
        image_url, source_url = info.get("thumburl", ""), info.get("descriptionurl", "")
        if not _wikimedia_file(image_url) or not _https(source_url, "commons.wikimedia.org"):
            continue
        if info.get("mime") not in {"image/jpeg", "image/png", "image/webp", "image/gif", "image/tiff"}:
            continue
        results.append(SearchImage(
            title=page.get("title", "").removeprefix("File:"), creator=artist,
            license=license_name, license_url=license_url, source_url=source_url, image_url=image_url,
        ))
        if len(results) == limit:
            break
    return results


def fetch_illustration(result: SearchImage) -> Illustration:
    url = str(result.image_url)
    if result.provider == "中国网站":
        from ppt_agent.china_search import download_image

        pixels, _ = normalize_image(download_image(url, MAX_IMAGE))
        return Illustration(pixels, result.title, result.credit, str(result.source_url))
    if not _wikimedia_file(url):
        raise ValueError("图片下载地址不属于 Wikimedia")
    with urlopen(Request(url, headers=HEADERS), timeout=12) as response:
        if not _wikimedia_file(response.geturl()):
            raise ValueError("图片下载重定向超出 Wikimedia")
        data = response.read(MAX_IMAGE + 1)
    pixels, _ = normalize_image(data)
    return Illustration(pixels, result.title, result.credit, str(result.source_url),
                        str(result.license_url) if result.license_url else "")


def search_china_images(query, limit=8):
    from ppt_agent.china_search import search_china

    results = {}
    for item in search_china(query, images=True):
        for url in item.images:
            if url not in results:
                results[url] = SearchImage(title=item.title, creator=item.publisher, license="授权待核对",
                                           source_url=item.url, image_url=url, provider="中国网站")
            if len(results) >= limit:
                return list(results.values())
    return list(results.values())
