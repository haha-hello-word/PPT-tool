"""Domestic search transport shared by evidence search and illustration lookup."""

import json
import os
import re
from urllib.error import URLError
from urllib.parse import urljoin, urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener


DEFAULT_ENDPOINT = "https://qianfan.baidubce.com/v2/ai_search/web_search"
DEFAULT_DOMAINS = ("gov.cn", "edu.cn", "news.cn", "people.com.cn", "wps.cn", "baidu.com", "bdimg.com", "baidubce.com")


def _domains():
    extra = [item.strip().lstrip(".") for item in os.environ.get("PPT_AGENT_SEARCH_DOMAINS", "").lower().split(",")]
    return tuple(dict.fromkeys((*DEFAULT_DOMAINS, *(name for name in extra
                                                  if re.fullmatch(r"(?:[a-z0-9-]+\.)+[a-z]{2,}", name)))))


def allowed_url(url, domains=None):
    domains = _domains() if domains is None else domains
    try:
        if not isinstance(url, str) or any(ch.isspace() or ord(ch) < 32 for ch in url):
            return False
        parsed = urlsplit(url)
        host = parsed.hostname or ""
        return (parsed.scheme == "https" and parsed.port in (None, 443)
                and parsed.username is None and parsed.password is None
                and any(host == domain or host.endswith("." + domain) for domain in domains))
    except (AttributeError, TypeError, ValueError):
        return False


class _NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


class _DomesticRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        if not allowed_url(urljoin(req.full_url, newurl)):
            raise URLError("图片跳转超出境内站点白名单")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def search(query, kind):
    key = os.environ.get("PPT_AGENT_SEARCH_API_KEY", "").strip()
    if not key:
        raise ValueError("请配置境内检索服务凭据 PPT_AGENT_SEARCH_API_KEY")
    endpoint = os.environ.get("PPT_AGENT_SEARCH_ENDPOINT", DEFAULT_ENDPOINT)
    if not allowed_url(endpoint):
        raise ValueError("境内检索服务地址超出站点白名单")
    keyword = re.sub(r"\bsite:\S+", "", query, flags=re.IGNORECASE).strip()
    scope = " OR ".join(f"site:{domain}" for domain in _domains())
    payload = {
        "messages": [{"role": "user", "content": f"{keyword} ({scope})"}],
        "resource_type_filter": [{"type": kind, "top_k": 8}],
    }
    request = Request(endpoint, data=json.dumps(payload).encode(),
                      headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"})
    with build_opener(_NoRedirect()).open(request, timeout=9) as response:
        raw = response.read(524_289)
    if len(raw) > 524_288:
        raise ValueError("境内检索返回数据过大")
    body = json.loads(raw)
    results = body.get("references", body.get("results")) if isinstance(body, dict) else None
    if not isinstance(results, list):
        raise ValueError("境内检索服务未返回可验证结果")
    return [item for item in results if isinstance(item, dict)
            and allowed_url(item.get("source_url") or item.get("url"))][:8]


def fetch_image(url, max_bytes):
    if not allowed_url(url):
        raise ValueError("图片来源超出境内站点白名单")
    with build_opener(_DomesticRedirect()).open(Request(url), timeout=9) as response:
        if not allowed_url(response.geturl()):
            raise ValueError("图片来源超出境内站点白名单")
        return response.read(max_bytes + 1)
