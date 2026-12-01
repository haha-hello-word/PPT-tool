"""Search mainland Chinese public sources and extract cited PPT material."""

from concurrent.futures import ThreadPoolExecutor
import csv
from dataclasses import dataclass
from io import StringIO
import json
import os
import re
from urllib.parse import urljoin, urlsplit
from urllib.request import Request

from lxml import etree, html

from ppt_agent.planner import _mentions_key, urlopen


@dataclass(frozen=True)
class Reference:
    title: str
    url: str
    publisher: str
    text: str = ""
    table: str = ""
    images: tuple[str, ...] = ()


# Public indexes work without a search account. Keep each request small and
# only fetch full articles for the best matching headlines.
INDEXES = (
    ("国家统计局", "https://www.stats.gov.cn/sj/zxfb/"),
    ("国家发展改革委", "https://www.ndrc.gov.cn/xwdt/"),
    ("中国人民银行", "https://www.pbc.gov.cn/goutongjiaoliu/113456/113469/index.html"),
    ("中国科学院", "https://www.cas.cn/kj/"),
    ("新华网财经", "https://www.news.cn/fortune/index.htm"),
    ("新华网科技", "https://www.news.cn/tech/index.htm"),
    ("新华网图片", "https://www.news.cn/photo/index.htm"),
    ("人民网图片", "https://pic.people.com.cn/"),
    ("人民网财经", "https://finance.people.com.cn/"),
    ("央视网", "https://news.cctv.com/"),
    ("中国新闻网", "https://www.chinanews.com.cn/"),
    ("中央网信办", "https://www.cac.gov.cn/"),
)
IMAGE_INDEXES = (INDEXES[0], INDEXES[6], INDEXES[7], INDEXES[8], INDEXES[9], INDEXES[10])
TRUSTED = ("gov.cn", "cas.cn", "news.cn", "xinhuanet.com", "people.com.cn", "cctv.com",
           "chinanews.com.cn", "chinadaily.com.cn", "cnr.cn", "gmw.cn", "ce.cn")
IMAGE_HOSTS = TRUSTED + ("peoplecdn.cn", "cctvpic.com", "qstheory.cn", "cns.com.cn")
HEADERS = {"User-Agent": "Course-PPT-Agent/1.2 (public-source educational research)", "Accept": "text/html"}
DOC_PATH = re.compile(r"(?:20\d{2}[/_-]|20\d{6}/|(?:content_|t20\d{6}|ARTI|c_\d{6})|/\d{7,}\.s?html?)", re.I)
NUMERIC = re.compile(r"[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?%?")


def _host(url):
    try:
        item = urlsplit(url)
        if item.scheme == "https" and item.username is None and item.port in (443, None):
            return item.hostname or ""
    except ValueError:
        pass
    return ""


def _allowed(url, domains):
    host = _host(url)
    return any(host == domain or host.endswith("." + domain) for domain in domains)


def is_china_image(url):
    return _allowed(url, IMAGE_HOSTS) and urlsplit(url).path.lower().endswith((".png", ".jpg", ".jpeg", ".webp", ".gif"))


def download_image(url, limit):
    if not is_china_image(url):
        raise ValueError("图片地址超出当前支持的中国网站范围")
    with urlopen(Request(url, headers={**HEADERS, "Accept": "image/*"}), timeout=9) as reply:
        return reply.read(limit + 1)


def _clean(text):
    return " ".join(text.split())


def contains_search_key(value):
    key = os.environ.get("BOCHA_API_KEY", "").strip()
    return bool(key and _mentions_key(value, key))


def _document(url):
    if not _allowed(url, TRUSTED):
        raise ValueError("网页地址超出支持范围")
    with urlopen(Request(url, headers=HEADERS), timeout=4) as reply:
        payload = reply.read(1_500_001)
        charset = reply.headers.get_content_charset()
    if len(payload) > 1_500_000:
        raise ValueError("公开页面超过读取上限")
    try:
        text = payload.decode(charset or "utf-8")
    except (UnicodeError, LookupError):
        text = payload.decode("gb18030", errors="replace")
    return html.fromstring(text)


def _terms(query):
    cleaned = re.sub(r"(?:商业计划书|演示课件|项目材料|PPT|背景资料|图片素材)$", "", query, flags=re.I).strip() or query
    base = re.findall(r"[a-z0-9]+|[\u3400-\u9fff]+", cleaned.lower())
    return {word[i:i + 2] for word in base if re.fullmatch(r"[\u3400-\u9fff]+", word)
            for i in range(len(word) - 1)} - {"中国", "我国", "数据", "图片", "材料", "世界"} | {
                word for word in base if re.fullmatch(r"[a-z0-9]{2,}", word)}


def _index(entry, terms):
    label, url = entry
    try:
        page = _document(url)
    except (OSError, ValueError, etree.LxmlError):
        return []
    results = {}
    for node in page.xpath('//a[@href]'):
        title = _clean(node.get("title") or node.text_content())
        target = urljoin(url, node.get("href"))
        score = sum(len(term) for term in terms if term in title.lower())
        if (score and 6 <= len(title) <= 120 and _allowed(target, TRUSTED) and
            DOC_PATH.search(urlsplit(target).path) and target not in results):
            authority = _allowed(target, ("stats.gov.cn", "pbc.gov.cn", "www.gov.cn", "ndrc.gov.cn"))
            results[target] = (score + 3 * authority, Reference(title, target, label))
    return sorted(results.values(), key=lambda item: -item[0])[:4]


def _bocha(query):
    key = os.environ.get("BOCHA_API_KEY", "").strip()
    if not key:
        return [], []
    if contains_search_key(query):
        raise ValueError("查询包含搜索密钥，请移除后重试")
    request = Request("https://api.bochaai.com/v1/web-search",
                      data=json.dumps({"query": query, "summary": True, "count": 10}).encode(),
                      headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"})
    with urlopen(request, timeout=7) as reply:
        payload = reply.read(400_001)
    if len(payload) > 400_000:
        raise ValueError("中文搜索响应超过上限")
    result = json.loads(payload.decode().replace(key, "[已隐藏]"))
    if result.get("code") != 200:
        raise ValueError("中文搜索服务未返回可用结果")
    data = result.get("data") or {}
    sites, photos = [], []
    for item in (data.get("webPages") or {}).get("value", ()):
        url, title = item.get("url", ""), _clean(item.get("name") or "")
        host = _host(url)
        if title and (host.endswith(".cn") or _allowed(url, TRUSTED)):
            text = _clean(item.get("summary") or item.get("snippet") or "")[:380]
            sites.append(Reference(title[:120], url, item.get("siteName") or host, text))
    for item in (data.get("images") or {}).get("value", ()):
        page, image = item.get("hostPageUrl", ""), item.get("contentUrl", "")
        if _allowed(page, TRUSTED) and is_china_image(image):
            photos.append(Reference(_clean(item.get("name") or "中文网页配图")[:120], page, _host(page), images=(image,)))
    return sites, photos


def _table_grid(table):
    lines = table.xpath("./tr | ./thead/tr | ./tbody/tr")
    if not 3 <= len(lines) <= 29:
        return []
    grid = {}
    for i, line in enumerate(lines):
        column = 0
        for cell in line.xpath("./td | ./th"):
            while (i, column) in grid:
                column += 1
            try:
                down, right = int(cell.get("rowspan", "1")), int(cell.get("colspan", "1"))
            except ValueError:
                return []
            if not (1 <= down <= 3 and 1 <= right <= 12 and i + down <= len(lines) and column + right <= 12):
                return []
            text = _clean(cell.text_content())
            for y in range(i, i + down):
                for x in range(column, column + right):
                    if (y, x) in grid:
                        return []
                    grid[y, x] = text
            column += right
    width = max((column + 1 for _, column in grid), default=0)
    if width < 2 or len(grid) != width * len(lines):
        return []
    return [[grid[i, j] for j in range(width)] for i in range(len(lines))]


def _safe_label(text):
    return text and (text[0] not in "=+-@" or NUMERIC.fullmatch(text))


def _table_content(container):
    for table in container.xpath(".//table")[:12]:
        rows = _table_grid(table)
        start = next((i for i, row in enumerate(rows) if row[0] and any(NUMERIC.fullmatch(cell) for cell in row[1:])), 0)
        if not 1 <= start <= 4 or not 2 <= len(rows) - start <= 25:
            continue
        headers, data = rows[:start], rows[start:]
        unit = next((row[0].partition("：")[2] or row[0].partition(":")[2] for row in headers
                     if len(set(row)) == 1 and re.match(r"单位[:：]", row[0])), "")
        labels = [row for row in headers if not (len(set(row)) == 1 and row[0].startswith("单位"))]
        names = [" / ".join(dict.fromkeys(cell for cell in column if cell)) for column in zip(*labels)]
        chosen = next((index for index in range(1, len(names)) if _safe_label(names[index]) and len(names[index]) <= 55 and
                       all(NUMERIC.fullmatch(row[index]) for row in data) and
                       len({row[index].endswith("%") for row in data}) == 1), None)
        if (chosen is None or any(not _safe_label(row[0]) or len(row[0]) > 60 for row in data)
            or len({row[0] for row in data}) != len(data)):
            continue
        value = names[chosen]
        unit = unit.strip() or ("%" if data[0][chosen].endswith("%") else "")
        if unit and len(unit) <= 12 and unit not in value:
            value += f"（{unit}）"
        period = all(re.fullmatch(r"20\d{2}年(?:\d{1,2}月)?", row[0]) for row in data)
        category = names[0] or ("统计期" if period else "项目")
        if not _safe_label(category) or category == value:
            continue
        stream = StringIO(newline="")
        writer = csv.writer(stream, lineterminator="\n")
        writer.writerow((category, value))
        writer.writerows((row[0], row[chosen].replace(",", "").removesuffix("%")) for row in data)
        return stream.getvalue()
    return ""


def _enrich(hit):
    if not _allowed(hit.url, TRUSTED):
        return hit
    try:
        doc = _document(hit.url)
    except (OSError, ValueError, etree.LxmlError):
        return hit
    containers = doc.xpath('//*[@id="article" or @id="articleContent" or @id="p-detail" or @id="text" or @id="detailContent"] | '
                           '//*[contains(translate(@class,"ABCDEFGHIJKLMNOPQRSTUVWXYZ","abcdefghijklmnopqrstuvwxyz"),"trs_editor") '
                           'or contains(@class,"left_zw") or contains(@class,"rm_txt_con") or contains(@class,"content clear clearfix")] | //article')
    article = containers[0] if containers else doc
    paragraphs = [_clean(node.text_content()) for node in article.xpath(".//p")]
    summary = next((line for line in paragraphs if 32 <= len(line) and
                    not any(word in line[:45] for word in ("ICP备", "版权", "责任编辑", "免责声明"))), hit.text)
    pictures = doc.xpath('//meta[@property="og:image"]/@content')
    for node in (article.xpath(".//img[@src or @data-src or @data-original]")[:28] if containers else []):
        pictures.append(node.get("data-src") or node.get("data-original") or node.get("src"))
    images = []
    for item in pictures:
        url = urljoin(hit.url, item or "")
        if (is_china_image(url) and url not in images and
            not re.search(r"logo|qrcode|zxcode|ewm|weixin|二维码|icon|footer|banner|share|avatar|hengping", url, re.I)):
            images.append(url)
    return Reference(hit.title, hit.url, hit.publisher, summary[:380], _table_content(article), tuple(images[:3]))


def search_china(query, *, images=False):
    query = _clean(query)[:100]
    if not query:
        raise ValueError("请输入中文资料或图片关键词")
    terms = _terms(query)
    key = os.environ.get("BOCHA_API_KEY", "").strip()
    if contains_search_key(query):
        raise ValueError("查询包含搜索密钥，请移除后重试")
    jobs = [(entry, terms) for entry in (IMAGE_INDEXES if images else INDEXES)]
    with ThreadPoolExecutor(max_workers=8) as executor:
        bocha = executor.submit(_bocha, query + (" 图片" if images else "")) if key else None
        ranked = [hit for batch in executor.map(lambda job: _index(*job), jobs) for hit in batch]
        try:
            extra, photos = bocha.result() if bocha else ([], [])
        except (OSError, ValueError, TypeError, KeyError, AttributeError):
            extra, photos = [], []
        ordered = [hit for _, hit in sorted(ranked, key=lambda item: -item[0])]
        unique = {}
        for hit in [*ordered, *extra]:
            unique.setdefault(hit.url, hit)
        selected = list(unique.values())[:6]
        inspected = list(executor.map(_enrich, selected))
    if images:
        return [hit for hit in [*inspected, *photos] if hit.images]
    return [hit for hit in inspected if hit.text or hit.table]
