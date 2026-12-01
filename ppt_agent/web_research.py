"""Opt-in search for public background evidence and presentation references."""

from dataclasses import dataclass
from hashlib import sha256
from html import unescape
import json
from pathlib import Path
import re
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen

from ppt_agent.china_search import search_china
from ppt_agent.sources import Source


@dataclass(frozen=True)
class PresentationExample:
    title: str
    url: str
    guidance: str = ""


@dataclass(frozen=True)
class WebResearch:
    sources: dict[str, Source]
    examples: tuple[PresentationExample, ...]
    missing: tuple[str, ...]


LAYOUT_REFERENCE = PresentationExample(
    "Slidev 公开布局示例", "https://sli.dev/builtin/layouts.html",
    "封面突出主题。分组要点用单列。对比内容用双栏。最后一页回顾关键结论。",
)


def _plain(text):
    return " ".join(re.sub(r"<[^>]*>", "", unescape(text)).split())


def _search(host, query, namespace):
    params = {"action": "query", "format": "json", "formatversion": 2, "utf8": 1}
    if namespace == 0:
        params.update(generator="search", gsrsearch=query, gsrnamespace=0, gsrlimit=4,
                      prop="extracts", exintro=1, explaintext=1, exchars=380, exlimit=4)
    else:
        params.update(list="search", srsearch=query, srnamespace=namespace, srprop="snippet", srlimit=6)
    request = Request(f"https://{host}/w/api.php?{urlencode(params)}",
                      headers={"User-Agent": "Course-PPT-Agent/0.10 (desktop education project)",
                               "Accept": "application/json"})
    with urlopen(request, timeout=7) as response:
        raw = response.read(262_145)
    if len(raw) > 262_144:
        raise ValueError("搜索响应过大")
    data = json.loads(raw)
    if "error" in data:
        raise ValueError("搜索服务返回错误")
    result = data.get("query", {})
    return sorted(result.get("pages", []), key=lambda hit: hit.get("index", 0)) if namespace == 0 else result.get("search", [])


def research_topic(topic, *, include_china=True):
    query = " ".join(topic.split())[:100]
    if not query:
        raise ValueError("搜索主题为空")
    sources, examples, missing = {}, [LAYOUT_REFERENCE], []
    if include_china:
        domestic = search_china(query)
        seen, tables = 0, 0
        for item in domestic:
            if item.text and seen < 4:
                seen += 1
                key = f"中文资料-{seen}"
                text = f"{item.title}\n{item.text}"
                sources[key] = Source(Path(f"{key}.txt"), sha256(text.encode()).hexdigest(), text,
                                      source_url=item.url, source_title=item.title, source_publisher=item.publisher)
            if item.table and tables < 2:
                tables += 1
                key = f"中文数据-{tables}"
                sources[key] = Source(Path(f"{key}.csv"), sha256(item.table.encode()).hexdigest(), item.table,
                                      source_url=item.url, source_title=item.title, source_publisher=item.publisher)
        if not domestic:
            missing.append("中文公开栏目未找到相关结果，继续检索补充来源")
    language = "zh" if re.search(r"[\u3400-\u9fff]", query) else "en"
    host = f"{language}.wikipedia.org"
    try:
        for hit in (_search(host, query, 0)[:4] if len(sources) < 2 else []):
            title = _plain(hit["title"])[:100]
            excerpt = _plain(hit.get("extract", ""))[:380]
            if not title or not excerpt:
                continue
            page = quote(hit["title"].replace(" ", "_"), safe="")
            text = f"{title}\n{excerpt}"
            key = f"联网资料-{len(sources) + 1}"
            sources[key] = Source(Path(f"{key}.txt"), sha256(text.encode()).hexdigest(), text,
                                  source_url=f"https://{host}/wiki/{page}", source_title=title, source_publisher="Wikipedia")
    except (OSError, ValueError, KeyError, TypeError):
        missing.append("网络资料搜索失败")
    if not sources and not missing:
        missing.append("没有找到相关网络资料")
    try:
        for hit in _search("commons.wikimedia.org", f"{query} presentation filemime:application/pdf", 6):
            name = hit["title"]
            if not name.startswith("File:") or not name.lower().endswith(".pdf"):
                continue
            if not re.search(r"presentation|slides?|演示|幻灯片|讲义", name + " " + _plain(hit["snippet"]), re.I):
                continue
            page = quote(name.replace(" ", "_"), safe=":")
            examples.append(PresentationExample(_plain(name.removeprefix("File:"))[:130],
                                                f"https://commons.wikimedia.org/wiki/{page}"))
            if len(examples) == 4:
                break
    except (OSError, ValueError, KeyError, TypeError):
        missing.append("公开演示搜索失败")
    if len(examples) == 1 and "公开演示搜索失败" not in missing:
        missing.append("没有找到相关公开演示")
    return WebResearch(sources, tuple(examples), tuple(missing))
