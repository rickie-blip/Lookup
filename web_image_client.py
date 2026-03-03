"""No-key web image lookup with optional domain filtering."""

from __future__ import annotations

import re
from typing import List, Optional, Sequence, Set
from urllib.parse import urlparse

import requests

from config import (
    HTTP_USER_AGENT,
    OPENVERSE_API_URL,
    REQUEST_TIMEOUT_SECONDS,
    WIKIMEDIA_API_URL,
)


COLOR_WORDS = {
    "black",
    "white",
    "red",
    "blue",
    "green",
    "navy",
    "gray",
    "grey",
    "heather",
    "corsa",
    "taupe",
    "fire",
    "moon",
    "crystal",
    "totally",
    "light",
    "dark",
}


def normalize_domains(domains: Optional[Sequence[str]]) -> List[str]:
    """Normalize domains for matching."""
    if not domains:
        return []
    normalized: List[str] = []
    seen: Set[str] = set()
    for domain in domains:
        value = (domain or "").strip().lower()
        if not value:
            continue
        value = value.removeprefix("http://").removeprefix("https://")
        value = value.split("/")[0].strip()
        if value and value not in seen:
            seen.add(value)
            normalized.append(value)
    return normalized


def _url_matches_domains(url: str, domains: Sequence[str]) -> bool:
    """Check whether URL host matches any allowed domain."""
    if not domains:
        return True
    host = (urlparse(url).netloc or "").lower()
    host = host.split(":")[0]
    return any(host == domain or host.endswith(f".{domain}") for domain in domains)


def _normalize_tokens(query: str) -> List[str]:
    cleaned = re.sub(r"[^A-Za-z0-9+\s-]", " ", query)
    cleaned = cleaned.replace("-", " ")
    return [token for token in cleaned.split() if token]


def _query_variants(query: str) -> List[str]:
    """Generate broader fallback queries for better match rate."""
    tokens = _normalize_tokens(query)
    if not tokens:
        return []

    variants: List[str] = []
    seen: Set[str] = set()

    def add_variant(value: str) -> None:
        normalized = " ".join(value.split()).strip()
        key = normalized.casefold()
        if normalized and key not in seen:
            seen.add(key)
            variants.append(normalized)

    add_variant(" ".join(tokens))
    add_variant(" ".join(tokens[:6]))
    add_variant(" ".join(tokens[:4]))

    no_color_tokens = [t for t in tokens if t.casefold() not in COLOR_WORDS]
    add_variant(" ".join(no_color_tokens))
    add_variant(" ".join(no_color_tokens[:5]))

    if tokens and tokens[0].casefold() in {"puma", "nike", "adidas", "reebok"}:
        add_variant(" ".join(tokens[1:]))
        add_variant(" ".join(tokens[1:5]))

    return variants


def _search_openverse(query: str, domains: Sequence[str]) -> List[str]:
    """Search Openverse image index and return up to 4 URLs."""
    params = {
        "q": query,
        "page_size": 20,
    }
    response = requests.get(
        OPENVERSE_API_URL,
        params=params,
        timeout=REQUEST_TIMEOUT_SECONDS,
        headers={"User-Agent": HTTP_USER_AGENT},
    )
    response.raise_for_status()
    payload = response.json()
    if not isinstance(payload, dict):
        return []
    results = payload.get("results", [])
    if not isinstance(results, list):
        return []

    urls: List[str] = []
    for item in results:
        if not isinstance(item, dict):
            continue
        url = item.get("url")
        if not isinstance(url, str) or not url:
            continue
        if not _url_matches_domains(url, domains):
            continue
        if url not in urls:
            urls.append(url)
        if len(urls) == 4:
            break
    return urls


def _search_wikimedia(query: str, domains: Sequence[str]) -> List[str]:
    """Search Wikimedia Commons and return up to 4 URLs."""
    search_query = f'"{query}" OR {query}'
    params = {
        "action": "query",
        "format": "json",
        "generator": "search",
        "gsrsearch": search_query,
        "gsrnamespace": 6,
        "gsrlimit": 20,
        "prop": "imageinfo",
        "iiprop": "url",
    }

    response = requests.get(
        WIKIMEDIA_API_URL,
        params=params,
        timeout=REQUEST_TIMEOUT_SECONDS,
        headers={"User-Agent": HTTP_USER_AGENT},
    )
    response.raise_for_status()
    payload = response.json()
    if not isinstance(payload, dict):
        return []
    pages = payload.get("query", {}).get("pages", {})
    if not isinstance(pages, dict):
        return []

    urls: List[str] = []
    for page in pages.values():
        if not isinstance(page, dict):
            continue
        imageinfo = page.get("imageinfo")
        if not isinstance(imageinfo, list) or not imageinfo:
            continue
        first_info = imageinfo[0]
        if not isinstance(first_info, dict):
            continue
        url = first_info.get("url")
        if not isinstance(url, str) or not url:
            continue
        if not _url_matches_domains(url, domains):
            continue
        if url not in urls:
            urls.append(url)
        if len(urls) == 4:
            break
    return urls


def search_web_images(query: str, domains: Optional[Sequence[str]] = None) -> List[str]:
    """Search the web for image URLs; optionally restrict to allowed domains."""
    allowed_domains = normalize_domains(domains)
    collected: List[str] = []

    for variant in _query_variants(query):
        for url in _search_openverse(variant, allowed_domains):
            if url not in collected:
                collected.append(url)
            if len(collected) == 4:
                return collected

        for url in _search_wikimedia(variant, allowed_domains):
            if url not in collected:
                collected.append(url)
            if len(collected) == 4:
                return collected

    return collected
