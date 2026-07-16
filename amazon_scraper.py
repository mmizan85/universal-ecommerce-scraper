#!/usr/bin/env python3
"""
🚀 Amazon Universal Scraper v1.0 – Professional, Advanced & Anti-Detection Ready
================================================================================

- Scrapes any category (electronics, books, clothing, etc.) up to N products.
- Optional deep-scrape: fetches each product's detail page and extracts ALL
  specification key-value pairs, then dynamically creates columns for each unique key
  (case-insensitive duplicates are automatically merged).
- SQLite export is automatically disabled when --deep-scrape is used
  (only CSV and Excel are generated for deep-scraped data).
- Uses rotating proxies (fallback to no proxy if proxies.txt missing or invalid).
- Beautiful console output with emojis and progress bars (tqdm).

Requirements:
    pip install requests beautifulsoup4 lxml pandas openpyxl tqdm

Usage:
    python amazon_scraper.py --category "Gaming Laptop" --target-count 50
    python amazon_scraper.py --category "Gaming Laptop" --target-count 20 --deep-scrape
"""

from __future__ import annotations

import argparse
import html as html_lib
import json
import logging
import random
import re
import sqlite3
import sys
import time
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime, timezone
from logging.handlers import RotatingFileHandler
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
from urllib.parse import quote_plus, urljoin
from urllib import robotparser

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from tqdm import tqdm

try:
    import lxml
    DEFAULT_PARSER = "lxml"
except ImportError:
    DEFAULT_PARSER = "html.parser"


# ==========================================================================
# 1. CUSTOM EXCEPTIONS
# ==========================================================================

class ScraperError(Exception):
    """Base exception for scraper."""
    pass

class MaxRetriesExceededError(ScraperError):
    """Raised after exhausting retries."""
    pass

class PageParsingError(ScraperError):
    """Raised when HTML parsing fails."""
    pass

class DataExportError(ScraperError):
    """Raised on export failures."""
    pass


# ==========================================================================
# 2. CONFIGURATION
# ==========================================================================

class ScraperConfig:
    """Central configuration for scraping behavior."""
    BASE_URL = "https://www.amazon.com"
    SEARCH_PATH = "/s"

    TARGET_ITEM_COUNT = 100
    MAX_PAGES = 25

    REQUEST_TIMEOUT = 15
    MAX_RETRIES = 4

    BACKOFF_BASE_SECONDS = 2.0
    BACKOFF_MAX_SECONDS = 60.0

    MIN_DELAY_BETWEEN_PAGES = 3.0
    MAX_DELAY_BETWEEN_PAGES = 7.0

    MIN_DELAY_DETAIL = 2.0
    MAX_DELAY_DETAIL = 5.0

    LOG_FILE = "amazon_scraper.log"

    HIGH_DEMAND_THRESHOLD = 5000
    MODERATE_THRESHOLD = 1000

    # Proxy settings
    PROXY_FILE = "proxies.txt"  # Optional: list of proxies (one per line)


# ==========================================================================
# 3. PROXY MANAGER (with fallback)
# ==========================================================================

class ProxyManager:
    """Manages a pool of proxies for rotation with graceful fallback."""
    def __init__(self, proxy_file: Optional[str] = None) -> None:
        self.proxies: List[str] = []
        if proxy_file and Path(proxy_file).exists():
            try:
                with open(proxy_file, 'r', encoding='utf-8') as f:
                    self.proxies = [line.strip() for line in f if line.strip()]
                if self.proxies:
                    logging.getLogger("AmazonScraper").info(f"✅ Loaded {len(self.proxies)} proxies from {proxy_file}")
                else:
                    logging.getLogger("AmazonScraper").warning(f"⚠️ Proxy file {proxy_file} is empty. Will run without proxies.")
            except Exception as e:
                logging.getLogger("AmazonScraper").warning(f"⚠️ Could not read proxy file {proxy_file}: {e}. Will run without proxies.")
        else:
            logging.getLogger("AmazonScraper").info("ℹ️ No proxy file found. Running without proxies.")

    def get_proxy(self) -> Optional[Dict[str, str]]:
        """Return a proxy dict for requests, or None if no proxies available."""
        if not self.proxies:
            return None
        proxy = random.choice(self.proxies)
        return {"http": proxy, "https": proxy}

    def update_proxies(self, sources: Optional[List[str]] = None) -> bool:
        """
        Fetch fresh proxies from reliable sources and update the proxy list.
        Returns True if successful, False otherwise.
        """
        if sources is None:
            sources = [
                "https://cdn.jsdelivr.net/gh/proxyscrape/free-proxy-list@main/proxies/all/data.txt",
                "https://cdn.jsdelivr.net/gh/proxifly/free-proxy-list@main/proxies/all/data.txt",
                "https://raw.githubusercontent.com/proxy-free/free-proxy-list/main/all.txt",
                "https://raw.githubusercontent.com/iplocate/free-proxy-list/main/all-proxies.txt",
            ]

        all_proxies: Set[str] = set()
        for url in sources:
            try:
                response = requests.get(url, timeout=10)
                if response.status_code == 200:
                    for line in response.text.splitlines():
                        line = line.strip()
                        if line and not line.startswith('#'):
                            parts = line.split()
                            if len(parts) >= 1 and ':' in parts[0]:
                                all_proxies.add(parts[0])
                            elif ':' in line:
                                all_proxies.add(line)
            except Exception as e:
                logging.getLogger("AmazonScraper").warning(f"⚠️ Could not fetch proxies from {url}: {e}")

        if all_proxies:
            proxy_file = self.proxies  # need to save to file
            # Actually we need to write to the file specified in config
            proxy_file_path = "proxies.txt"
            try:
                with open(proxy_file_path, 'w', encoding='utf-8') as f:
                    f.write("\n".join(sorted(all_proxies)))
                # Reload proxies
                self.proxies = list(all_proxies)
                logging.getLogger("AmazonScraper").info(f"✅ Updated proxies: {len(self.proxies)} proxies loaded.")
                return True
            except Exception as e:
                logging.getLogger("AmazonScraper").error(f"❌ Failed to write proxy file: {e}")
                return False
        else:
            logging.getLogger("AmazonScraper").warning("⚠️ No proxies fetched. Continuing without proxies.")
            return False


# ==========================================================================
# 4. BROWSER PROFILES (expanded)
# ==========================================================================

BROWSER_PROFILES: List[Dict[str, str]] = [
    {
        "user_agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
        "sec_ch_ua": '"Google Chrome";v="125", "Chromium";v="125", "Not.A/Brand";v="24"',
        "sec_ch_ua_platform": '"Windows"',
        "sec_ch_ua_mobile": "?0",
        "accept_language": "en-US,en;q=0.9",
    },
    {
        "user_agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        "sec_ch_ua": '"Google Chrome";v="124", "Chromium";v="124", "Not.A/Brand";v="24"',
        "sec_ch_ua_platform": '"macOS"',
        "sec_ch_ua_mobile": "?0",
        "accept_language": "en-US,en;q=0.9",
    },
    {
        "user_agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:126.0) Gecko/20100101 Firefox/126.0",
        "accept_language": "en-US,en;q=0.5",
    },
    {
        "user_agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10.15; rv:126.0) Gecko/20100101 Firefox/126.0",
        "accept_language": "en-US,en;q=0.5",
    },
    {
        "user_agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.4 Safari/605.1.15",
        "accept_language": "en-US,en;q=0.9",
    },
    {
        "user_agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36 Edg/125.0.0.0",
        "sec_ch_ua": '"Microsoft Edge";v="125", "Chromium";v="125", "Not.A/Brand";v="24"',
        "sec_ch_ua_platform": '"Windows"',
        "sec_ch_ua_mobile": "?0",
        "accept_language": "en-US,en;q=0.9",
    },
    # Additional mobile profiles
    {
        "user_agent": "Mozilla/5.0 (iPhone; CPU iPhone OS 17_4 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.4 Mobile/15E148 Safari/604.1",
        "accept_language": "en-US,en;q=0.9",
    },
    {
        "user_agent": "Mozilla/5.0 (Linux; Android 13; SM-G998B) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Mobile Safari/537.36",
        "sec_ch_ua": '"Google Chrome";v="124", "Chromium";v="124", "Not.A/Brand";v="24"',
        "sec_ch_ua_platform": '"Android"',
        "sec_ch_ua_mobile": "?1",
        "accept_language": "en-US,en;q=0.9",
    },
]

BLOCK_SIGNATURES = [
    "api-services-support@amazon.com",
    "enter the characters you see below",
    "sorry, we just need to make sure you're not a robot",
    "/errors/validatecaptcha",
    "to discuss automated access to amazon data",
]


# ==========================================================================
# 5. DATA MODEL
# ==========================================================================

@dataclass
class Product:
    """Product record with base fields and optional detail specs."""
    # Base fields
    asin: Optional[str]
    brand: Optional[str]
    cleaned_title: Optional[str]
    category_specific_specs: Optional[str]
    price_usd: Optional[float]
    list_price_usd: Optional[float]
    discount_percentage: float
    rating: Optional[float]
    reviews_count: Optional[int]
    popularity_tier: Optional[str]
    is_prime: bool
    bestseller_badge: bool
    product_url: Optional[str]
    image_url: Optional[str]
    scraped_at: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())

    # Detail specs as dict (only used during deep scrape)
    detail_specs: Optional[Dict[str, str]] = None


# ==========================================================================
# 6. NETWORK & HEADER MANAGEMENT
# ==========================================================================

class BrowserProfileManager:
    def __init__(self, profiles: List[Dict[str, str]]) -> None:
        if not profiles:
            raise ValueError("At least one browser profile required.")
        self._profiles = profiles

    def get_random_profile(self) -> Dict[str, str]:
        return random.choice(self._profiles)

    def build_headers(self, referer: Optional[str] = None) -> Dict[str, str]:
        profile = self.get_random_profile()
        headers = {
            "User-Agent": profile["user_agent"],
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,"
                      "image/avif,image/webp,*/*;q=0.8",
            "Accept-Language": profile.get("accept_language", "en-US,en;q=0.9"),
            "Accept-Encoding": "gzip, deflate, br",
            "Connection": "keep-alive",
            "Upgrade-Insecure-Requests": "1",
            "Sec-Fetch-Dest": "document",
            "Sec-Fetch-Mode": "navigate",
            "Sec-Fetch-Site": "same-origin" if referer else "none",
            "Sec-Fetch-User": "?1",
            "Cache-Control": "max-age=0",
            "DNT": "1",
        }
        # Add client-hints for Chromium
        if "sec_ch_ua" in profile:
            headers["Sec-Ch-Ua"] = profile["sec_ch_ua"]
            headers["Sec-Ch-Ua-Mobile"] = profile.get("sec_ch_ua_mobile", "?0")
            headers["Sec-Ch-Ua-Platform"] = profile.get("sec_ch_ua_platform", '"Windows"')
        if referer:
            headers["Referer"] = referer
        return headers


class RateLimiter:
    def __init__(self, config: ScraperConfig, logger: logging.Logger) -> None:
        self.config = config
        self.logger = logger

    def polite_delay(self) -> None:
        delay = random.uniform(self.config.MIN_DELAY_BETWEEN_PAGES, self.config.MAX_DELAY_BETWEEN_PAGES)
        self.logger.info(f"⏳ Politeness delay: sleeping {delay:.2f}s")
        time.sleep(delay)

    def detail_delay(self) -> None:
        delay = random.uniform(self.config.MIN_DELAY_DETAIL, self.config.MAX_DELAY_DETAIL)
        self.logger.info(f"⏳ Detail page delay: sleeping {delay:.2f}s")
        time.sleep(delay)

    def backoff_delay(self, attempt: int) -> None:
        base = min(
            self.config.BACKOFF_BASE_SECONDS * (2 ** (attempt - 1)),
            self.config.BACKOFF_MAX_SECONDS,
        )
        jitter = random.uniform(0, base * 0.5)
        delay = base + jitter
        self.logger.warning(f"⏳ Backing off for {delay:.2f}s before retry {attempt + 1}.")
        time.sleep(delay)


class RobotsPolicyChecker:
    def __init__(self, base_url: str, logger: logging.Logger) -> None:
        self.base_url = base_url
        self.logger = logger

    def warn_if_disallowed(self, path: str, user_agent: str = "*") -> None:
        robots_url = urljoin(self.base_url, "/robots.txt")
        try:
            parser = robotparser.RobotFileParser()
            parser.set_url(robots_url)
            parser.read()
            allowed = parser.can_fetch(user_agent, urljoin(self.base_url, path))
        except Exception as exc:
            self.logger.warning(f"⚠️ Could not verify robots.txt: {exc}")
            return
        if not allowed:
            self.logger.warning(
                f"⚠️ robots.txt DISALLOWS '{path}'. Proceed at your own risk. "
                "Consider using the official Amazon Product Advertising API."
            )


# ==========================================================================
# 7. AMAZON SCRAPER (with proxy support)
# ==========================================================================

class AmazonScraper:
    def __init__(
        self,
        category: str,
        config: ScraperConfig,
        profile_manager: BrowserProfileManager,
        rate_limiter: RateLimiter,
        proxy_manager: ProxyManager,
        logger: logging.Logger,
    ) -> None:
        self.category = category
        self.config = config
        self.profile_manager = profile_manager
        self.rate_limiter = rate_limiter
        self.proxy_manager = proxy_manager
        self.logger = logger
        self.session = requests.Session()
        self._last_url: Optional[str] = None

    def _get_proxies(self) -> Optional[Dict[str, str]]:
        """Get proxy dict from manager (returns None if no proxies)."""
        return self.proxy_manager.get_proxy()

    def build_search_url(self, page: int) -> str:
        query = quote_plus(self.category)
        url = f"{self.config.BASE_URL}{self.config.SEARCH_PATH}?k={query}"
        if page > 1:
            url += f"&page={page}"
        return url

    def _looks_blocked(self, response: requests.Response) -> bool:
        if response.status_code in (503, 429, 403):
            return True
        if "/errors/" in response.url:
            return True
        lowered = response.text.lower()
        return any(sig in lowered for sig in BLOCK_SIGNATURES)

    def fetch_page(self, page: int) -> Optional[str]:
        url = self.build_search_url(page)
        for attempt in range(1, self.config.MAX_RETRIES + 1):
            headers = self.profile_manager.build_headers(referer=self._last_url)
            proxies = self._get_proxies()
            self.logger.info(f"🌐 Fetching page {page} (attempt {attempt}): {url}")
            try:
                response = self.session.get(
                    url,
                    headers=headers,
                    proxies=proxies,
                    timeout=self.config.REQUEST_TIMEOUT,
                )
            except Exception as exc:
                self.logger.warning(f"❌ Error fetching page {page}: {exc}")
                self.rate_limiter.backoff_delay(attempt)
                continue

            if response.status_code == 200 and not self._looks_blocked(response):
                self.logger.info(f"✅ Page {page} fetched ({len(response.text)} bytes).")
                self._last_url = url
                return response.text

            self.logger.warning(f"⚠️ Page {page} failed (HTTP {response.status_code}). Retrying...")
            self.rate_limiter.backoff_delay(attempt)

        raise MaxRetriesExceededError(f"Could not fetch page {page} after {self.config.MAX_RETRIES} attempts.")

    def fetch_detail_page(self, product_url: str) -> Optional[str]:
        if not product_url or product_url == "N/A":
            return None
        url = urljoin(self.config.BASE_URL, product_url)
        for attempt in range(1, self.config.MAX_RETRIES + 1):
            headers = self.profile_manager.build_headers(referer=self.config.BASE_URL)
            proxies = self._get_proxies()
            try:
                response = self.session.get(
                    url,
                    headers=headers,
                    proxies=proxies,
                    timeout=self.config.REQUEST_TIMEOUT,
                )
            except Exception as exc:
                self.logger.warning(f"❌ Detail page error for {url}: {exc}")
                self.rate_limiter.backoff_delay(attempt)
                continue

            if response.status_code == 200 and not self._looks_blocked(response):
                self.logger.info(f"✅ Detail page fetched: {url}")
                return response.text
            self.logger.warning(f"⚠️ Detail page attempt {attempt} failed for {url} (HTTP {response.status_code})")
            self.rate_limiter.backoff_delay(attempt)

        self.logger.error(f"❌ Failed to fetch detail page {url} after {self.config.MAX_RETRIES} attempts.")
        return None


# ==========================================================================
# 8. DETAIL PAGE PARSER (UNIVERSAL)
# ==========================================================================

class DetailParser:
    """Extracts ALL specification key-value pairs from detail page."""
    @classmethod
    def parse_detail_page(cls, html: str) -> Dict[str, str]:
        if not html:
            return {}
        try:
            soup = BeautifulSoup(html, DEFAULT_PARSER)
        except Exception as exc:
            logging.getLogger("AmazonScraper").error(f"Failed to parse detail HTML: {exc}")
            return {}

        details = {}

        # Target <tr class="po-*">
        for tr in soup.select("tr[class*='po-']"):
            label_cell = tr.select_one("td.a-span3") or tr.select_one("th")
            value_cell = tr.select_one("td.a-span9") or tr.select_one("td")
            if label_cell and value_cell:
                label = label_cell.get_text(strip=True).rstrip(":")
                value = value_cell.get_text(strip=True)
                if label and value:
                    details[label] = value

        # Fallback: prodDetTable
        if not details:
            table = soup.select_one("table.prodDetTable") or soup.select_one("table.a-keyvalue")
            if table:
                for row in table.select("tr"):
                    th = row.select_one("th")
                    td = row.select_one("td")
                    if th and td:
                        label = th.get_text(strip=True).rstrip(":")
                        value = td.get_text(strip=True)
                        if label and value:
                            details[label] = value

        # Fallback: detail bullets
        if not details:
            bullet_div = soup.select_one("div#detailBullets_feature_div")
            if bullet_div:
                for item in bullet_div.select("span.a-text-bold"):
                    label = item.get_text(strip=True).rstrip(":")
                    parent = item.parent
                    if parent:
                        full_text = parent.get_text(strip=True)
                        if label and ":" in full_text:
                            value = full_text.split(":", 1)[-1].strip()
                            if value:
                                details[label] = value

        return details


# ==========================================================================
# 9. DATA PROCESSOR
# ==========================================================================

class DataProcessor:
    SEARCH_RESULT_SELECTOR = 'div[data-component-type="s-search-result"]'

    _UNICODE_PUNCT_MAP = {
        "\u201c": '"', "\u201d": '"',
        "\u2018": "'", "\u2019": "'",
        "\u2013": "-", "\u2014": "-",
        "\u2026": "...",
    }
    _IMAGE_SUFFIX_RE = re.compile(r"\._.*?_(?=\.\w{3,4}$)")
    _TRACKING_CODE_RE = re.compile(r"[\(\[]\s*[A-Z0-9]{5,}\s*[\)\]]")
    _MARKETING_FLUFF_RE = re.compile(
        r"\b(sponsored|free shipping|limited time offer|hot sale|flash sale|"
        r"today's deal|new arrival|best value|amazing deal|must have)\b",
        re.IGNORECASE,
    )

    def __init__(self, logger: logging.Logger, base_url: str, config: ScraperConfig) -> None:
        self.logger = logger
        self.base_url = base_url
        self.config = config

    def parse_listing_page(self, html: str) -> List[Any]:
        try:
            soup = BeautifulSoup(html, DEFAULT_PARSER)
        except Exception as exc:
            raise PageParsingError(f"Could not parse listing page: {exc}") from exc
        containers = soup.select(self.SEARCH_RESULT_SELECTOR)
        self.logger.info(f"📦 Located {len(containers)} candidate product blocks.")
        return containers

    def build_product(self, container: Any) -> Optional[Product]:
        asin = "unknown"
        try:
            asin = container.get("data-asin") or None
            cleaned_title = self.clean_title(self._extract_title(container))
            url_raw = self._extract_url(container)

            if not cleaned_title or not url_raw:
                self.logger.warning(f"⏭️ Skipping item with missing title/url (asin={asin}).")
                return None

            brand = self.extract_brand_from_title(cleaned_title)
            category_specs = self.extract_category_specs_from_title(cleaned_title)

            price = self.parse_price(self._extract_price(container))
            list_price = self.parse_price(self._extract_list_price(container))
            if list_price is None:
                list_price = price
            discount_pct = self.compute_discount_percentage(list_price, price)

            rating = self.parse_rating(self._extract_rating(container))
            reviews_count = self.parse_reviews_count(self._extract_reviews(container))
            popularity_tier = self.compute_popularity_tier(reviews_count, self.config)

            is_prime = self._extract_is_prime(container)
            bestseller_badge = self._extract_bestseller_badge(container)

            image_url = self._to_high_res_image_url(self._extract_image_url(container))

            return Product(
                asin=asin,
                brand=brand,
                cleaned_title=cleaned_title,
                category_specific_specs=category_specs,
                price_usd=price,
                list_price_usd=list_price,
                discount_percentage=discount_pct,
                rating=rating,
                reviews_count=reviews_count,
                popularity_tier=popularity_tier,
                is_prime=is_prime,
                bestseller_badge=bestseller_badge,
                product_url=urljoin(self.base_url, url_raw),
                image_url=image_url,
            )
        except Exception as exc:
            self.logger.error(f"❌ Failed to parse container (asin={asin}): {exc}")
            return None

    # ---- extraction helpers ----
    @staticmethod
    def _extract_title(container: Any) -> Optional[str]:
        node = container.select_one("h2 span") or container.select_one("span.a-text-normal")
        return node.get_text(strip=True) if node else None

    @staticmethod
    def _extract_price(container: Any) -> Optional[str]:
        node = container.select_one("span.a-price:not(.a-text-price) > span.a-offscreen")
        if node:
            return node.get_text(strip=True)
        node = container.select_one("span.a-price > span.a-offscreen")
        if node:
            return node.get_text(strip=True)
        whole = container.select_one("span.a-price-whole")
        fraction = container.select_one("span.a-price-fraction")
        if whole:
            frac_text = fraction.get_text(strip=True) if fraction else "00"
            return f"{whole.get_text(strip=True)}.{frac_text}"
        return None

    @staticmethod
    def _extract_list_price(container: Any) -> Optional[str]:
        node = container.select_one("span.a-price.a-text-price span.a-offscreen")
        if node:
            return node.get_text(strip=True)
        node = container.select_one("span.a-text-strike")
        return node.get_text(strip=True) if node else None

    @staticmethod
    def _extract_rating(container: Any) -> Optional[str]:
        node = container.select_one("span.a-icon-alt") or container.select_one("i.a-icon-star-small span")
        return node.get_text(strip=True) if node else None

    @staticmethod
    def _extract_reviews(container: Any) -> Optional[str]:
        node = (
            container.select_one("span.a-size-base.s-underline-text") or
            container.select_one("a.a-link-normal span.a-size-base") or
            container.select_one("span.a-size-base.a-color-secondary") or
            container.select_one("span.a-size-base")
        )
        if node:
            text = node.get_text(strip=True)
            if re.search(r"\d", text):
                return text
        return None

    @staticmethod
    def _extract_url(container: Any) -> Optional[str]:
        node = container.select_one("a.a-link-normal.s-no-outline") or container.select_one("h2 a")
        return node.get("href") if node else None

    @staticmethod
    def _extract_image_url(container: Any) -> Optional[str]:
        node = container.select_one("img.s-image")
        if node is None:
            return None
        return node.get("src") or node.get("data-src")

    @staticmethod
    def _extract_is_prime(container: Any) -> bool:
        if container.select_one("i.a-icon-prime") is not None:
            return True
        for element in container.select("[aria-label]"):
            if "prime" in element.get("aria-label", "").lower():
                return True
        for span in container.select("span.a-icon-prime, span.a-color-prime"):
            if span.get_text(strip=True).lower() == "prime":
                return True
        return False

    @staticmethod
    def _extract_bestseller_badge(container: Any) -> bool:
        badge_node = container.select_one("span.a-badge-text")
        if badge_node:
            text = badge_node.get_text(strip=True).lower()
            if "best seller" in text or "bestseller" in text or "climate pledge friendly" in text:
                return True
        for element in container.select("[aria-label]"):
            label = element.get("aria-label", "").lower()
            if "best seller" in label or "bestseller" in label or "climate pledge friendly" in label:
                return True
        if container.select_one('img[alt*="Climate Pledge Friendly"]') is not None:
            return True
        for span in container.select("span.a-badge, span.a-size-small.a-color-secondary"):
            text = span.get_text(strip=True).lower()
            if "best seller" in text or "bestseller" in text:
                return True
        return False

    def _to_high_res_image_url(self, url: Optional[str]) -> Optional[str]:
        if not url:
            return None
        return self._IMAGE_SUFFIX_RE.sub("", url)

    # ---- text cleaning ----
    @classmethod
    def clean_text(cls, raw: Optional[str]) -> Optional[str]:
        if raw is None:
            return None
        text = html_lib.unescape(raw)
        text = re.sub(r"<[^>]+>", " ", text)
        for unicode_char, ascii_equiv in cls._UNICODE_PUNCT_MAP.items():
            text = text.replace(unicode_char, ascii_equiv)
        text = "".join(ch for ch in text if ch.isprintable())
        text = unicodedata.normalize("NFKD", text)
        text = text.encode("ascii", "ignore").decode("ascii")
        text = re.sub(r"\s+", " ", text).strip()
        return text or None

    @classmethod
    def clean_title(cls, raw: Optional[str]) -> Optional[str]:
        text = cls.clean_text(raw)
        if not text:
            return None
        text = cls._TRACKING_CODE_RE.sub("", text)
        text = cls._MARKETING_FLUFF_RE.sub("", text)
        text = re.sub(r"!{2,}", "!", text)
        text = re.sub(r"\s{2,}", " ", text).strip(" -,|")
        return text or None

    # ---- brand / spec from title ----
    @staticmethod
    def extract_brand_from_title(title: Optional[str]) -> str:
        if not title:
            return "N/A"
        words = title.split()
        for word in words:
            clean_word = word.strip(",.-|_ ")
            if clean_word.isalpha():
                return clean_word
        return "N/A"

    _RAM_RE = re.compile(r"(\d{1,3}\s?GB)\s*(?:RAM|Memory|DDR\d?)", re.IGNORECASE)
    _STORAGE_WITH_TYPE_RE = re.compile(r"(\d{1,4}\s?(?:GB|TB)\s*(?:SSD|HDD|eMMC))", re.IGNORECASE)
    _STORAGE_BARE_RE = re.compile(r"(\d{1,4}\s?(?:GB|TB))\b", re.IGNORECASE)
    _DISPLAY_RE = re.compile(r'(\d{1,2}(?:\.\d)?\s*(?:"|inches|inch|-inch))', re.IGNORECASE)
    _SPEC_PATTERNS = [
        ("RAM", _RAM_RE),
        ("Storage", _STORAGE_WITH_TYPE_RE),
        ("Storage", _STORAGE_BARE_RE),
        ("Display", _DISPLAY_RE),
    ]

    def extract_category_specs_from_title(self, title: Optional[str]) -> str:
        if not title:
            return "N/A"
        for label, pattern in self._SPEC_PATTERNS:
            match = pattern.search(title)
            if match:
                value = re.sub(r"\s+", " ", match.group(1)).strip()
                return f"{label}: {value}"
        return "N/A"

    # ---- numeric parsing ----
    @staticmethod
    def parse_price(raw: Optional[str]) -> Optional[float]:
        if not raw:
            return None
        match = re.search(r"(\d[\d,]*\.?\d*)", raw)
        if not match:
            return None
        try:
            return float(match.group(1).replace(",", ""))
        except ValueError:
            return None

    @staticmethod
    def parse_rating(raw: Optional[str]) -> Optional[float]:
        if not raw:
            return None
        match = re.search(r"(\d+(?:\.\d+)?)\s*out of\s*5", raw, re.IGNORECASE)
        if not match:
            match = re.search(r"(\d+(?:\.\d+)?)", raw)
        if not match:
            return None
        try:
            value = float(match.group(1))
            return value if 0.0 <= value <= 5.0 else None
        except ValueError:
            return None

    @staticmethod
    def parse_reviews_count(raw: Optional[str]) -> Optional[int]:
        if not raw:
            return None
        digits = re.sub(r"[^\d]", "", raw)
        if not digits:
            return None
        try:
            return int(digits)
        except ValueError:
            return None

    # ---- computed fields ----
    @staticmethod
    def compute_discount_percentage(list_price: Optional[float], price: Optional[float]) -> float:
        if list_price is None or price is None or list_price <= 0:
            return 0.0
        if list_price <= price:
            return 0.0
        return round(((list_price - price) / list_price) * 100, 2)

    @staticmethod
    def compute_popularity_tier(reviews_count: Optional[int], config: ScraperConfig) -> str:
        if reviews_count is None:
            return "N/A"
        if reviews_count > config.HIGH_DEMAND_THRESHOLD:
            return "High Demand"
        if reviews_count >= config.MODERATE_THRESHOLD:
            return "Moderate"
        return "Low Demand"

    @staticmethod
    def deduplicate(products: List[Product]) -> List[Product]:
        seen: Set[str] = set()
        unique: List[Product] = []
        for product in products:
            key = product.asin or product.product_url
            if key and key not in seen:
                seen.add(key)
                unique.append(product)
        return unique

    # ---- enrich with detail specs ----
    def enrich_with_detail(self, product: Product, detail_html: str) -> Product:
        if not detail_html:
            return product
        details = DetailParser.parse_detail_page(detail_html)
        if details:
            product.detail_specs = details
        return product


# ==========================================================================
# 10. DATA EXPORTER (DYNAMIC COLUMNS, SQLite optional)
# ==========================================================================

class DataExporter:
    BASE_COLUMNS = [
        "ASIN", "Brand", "Cleaned_Title", "Category_Specific_Specs",
        "Price_USD", "List_Price_USD", "Discount_Percentage",
        "Rating", "Reviews_Count", "Popularity_Tier",
        "Is_Prime", "Bestseller_Badge", "Product_URL", "Image_URL",
    ]

    _FLOAT_COLUMNS = ["Price_USD", "List_Price_USD", "Discount_Percentage", "Rating"]
    _BOOL_COLUMNS = ["Is_Prime", "Bestseller_Badge"]
    _INT_COLUMNS = ["Reviews_Count"]

    def __init__(self, output_dir: Path, base_filename: str, logger: logging.Logger,
                 detail_keys: Optional[List[str]] = None,
                 include_sqlite: bool = True) -> None:
        self.output_dir = output_dir
        self.base_filename = base_filename
        self.logger = logger
        self.detail_keys = detail_keys or []
        self.include_sqlite = include_sqlite
        self.output_dir.mkdir(parents=True, exist_ok=True)

        # Build final column list with case-insensitive duplicate removal
        all_columns = self.BASE_COLUMNS + self.detail_keys
        seen = set()
        unique_columns = []
        for col in all_columns:
            lower = col.lower()
            if lower not in seen:
                seen.add(lower)
                unique_columns.append(col)
        self.export_columns = unique_columns

    def _product_to_row(self, product: Product) -> Dict[str, Any]:
        row = {
            "ASIN": product.asin or "",
            "Brand": product.brand or "",
            "Cleaned_Title": product.cleaned_title or "",
            "Category_Specific_Specs": product.category_specific_specs or "",
            "Price_USD": product.price_usd,
            "List_Price_USD": product.list_price_usd,
            "Discount_Percentage": product.discount_percentage,
            "Rating": product.rating,
            "Reviews_Count": product.reviews_count,
            "Popularity_Tier": product.popularity_tier or "",
            "Is_Prime": product.is_prime,
            "Bestseller_Badge": product.bestseller_badge,
            "Product_URL": product.product_url or "",
            "Image_URL": product.image_url or "",
        }
        # Add detail columns (only those not in BASE)
        if product.detail_specs:
            for key in self.export_columns:
                if key not in self.BASE_COLUMNS:
                    row[key] = product.detail_specs.get(key, "")
        else:
            for key in self.export_columns:
                if key not in self.BASE_COLUMNS:
                    row[key] = ""
        return row

    def _to_dataframe(self, products: List[Product]) -> pd.DataFrame:
        rows = [self._product_to_row(p) for p in products]
        df = pd.DataFrame(rows, columns=self.export_columns)

        # Type conversions
        for col in self._FLOAT_COLUMNS:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").astype("float64")
        for col in self._INT_COLUMNS:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")
        for col in self._BOOL_COLUMNS:
            if col in df.columns:
                df[col] = df[col].astype(bool)

        string_columns = [
            c for c in self.export_columns
            if c not in self._FLOAT_COLUMNS + self._INT_COLUMNS + self._BOOL_COLUMNS
        ]
        for col in string_columns:
            if col in df.columns:
                df[col] = df[col].astype("string")
        return df

    def export_csv(self, products: List[Product]) -> Path:
        path = self.output_dir / f"{self.base_filename}.csv"
        try:
            df = self._to_dataframe(products)
            df.to_csv(path, index=False, encoding="utf-8")
            self.logger.info(f"✅ CSV export successful: {path}")
            return path
        except Exception as exc:
            raise DataExportError(f"CSV export failed: {exc}") from exc

    def export_excel(self, products: List[Product]) -> Path:
        path = self.output_dir / f"{self.base_filename}.xlsx"
        try:
            df = self._to_dataframe(products)
            sheet_name = "Scraped Data"
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name=sheet_name)
                worksheet = writer.sheets[sheet_name]

                header_fill = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")
                header_font = Font(bold=True)
                thin_side = Side(style="thin", color="B7B7B7")
                thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

                for row in worksheet.iter_rows(min_row=1, max_row=len(df)+1, min_col=1, max_col=len(df.columns)):
                    for cell in row:
                        cell.border = thin_border
                        if cell.row == 1:
                            cell.fill = header_fill
                            cell.font = header_font

                for col_idx, column in enumerate(df.columns, start=1):
                    content_width = df[column].apply(lambda v: len(str(v))).max()
                    max_len = max(int(content_width), len(column)) + 2
                    worksheet.column_dimensions[get_column_letter(col_idx)].width = min(max_len, 60)

                worksheet.freeze_panes = "A2"
            self.logger.info(f"✅ Excel export successful: {path}")
            return path
        except Exception as exc:
            raise DataExportError(f"Excel export failed: {exc}") from exc

    def export_sqlite(self, products: List[Product]) -> Optional[Path]:
        """Export to SQLite only if include_sqlite is True."""
        if not self.include_sqlite:
            self.logger.info("ℹ️ SQLite export disabled (deep-scrape mode).")
            return None

        suffix = "_deep" if self.detail_keys else "_normal"
        path = self.output_dir / f"amazon_products{suffix}.db"
        try:
            rows = [self._product_to_row(p) for p in products]
            conn = sqlite3.connect(path)
            try:
                cursor = conn.cursor()
                cursor.execute("DROP TABLE IF EXISTS scraped_data")

                # Build dynamic CREATE TABLE
                columns_def = ["id INTEGER PRIMARY KEY AUTOINCREMENT"]
                for col in self.export_columns:
                    if col in self._FLOAT_COLUMNS:
                        col_type = "REAL"
                    elif col in self._INT_COLUMNS:
                        col_type = "INTEGER"
                    elif col in self._BOOL_COLUMNS:
                        col_type = "INTEGER"
                    else:
                        col_type = "TEXT"
                    columns_def.append(f"{col} {col_type}")

                create_sql = f"CREATE TABLE scraped_data ({', '.join(columns_def)})"
                cursor.execute(create_sql)
                cursor.execute("CREATE INDEX idx_scraped_data_asin ON scraped_data(ASIN)")

                columns_sql = ", ".join(self.export_columns)
                placeholders_sql = ", ".join(["?"] * len(self.export_columns))
                insert_sql = f"INSERT INTO scraped_data ({columns_sql}) VALUES ({placeholders_sql})"

                params = [
                    tuple(
                        int(row[col]) if isinstance(row[col], bool) else row[col]
                        for col in self.export_columns
                    )
                    for row in rows
                ]
                cursor.executemany(insert_sql, params)
                conn.commit()
            finally:
                conn.close()
            self.logger.info(f"✅ SQLite export successful: {path}")
            return path
        except Exception as exc:
            raise DataExportError(f"SQLite export failed: {exc}") from exc

    def export_all(self, products: List[Product]) -> Dict[str, Optional[Path]]:
        result = {
            "csv": self.export_csv(products),
            "excel": self.export_excel(products),
        }
        sqlite_path = self.export_sqlite(products)
        if sqlite_path:
            result["sqlite"] = sqlite_path
        return result


# ==========================================================================
# 11. PIPELINE (ORCHESTRATION)
# ==========================================================================

class AmazonScraperPipeline:
    def __init__(self, category: str, config: ScraperConfig, logger: logging.Logger,
                 deep_scrape: bool = False) -> None:
        self.category = category
        self.config = config
        self.logger = logger
        self.deep_scrape = deep_scrape

        self.proxy_manager = ProxyManager(config.PROXY_FILE)
        # Optionally update proxies from internet (uncomment if needed)
        # self.proxy_manager.update_proxies()

        self.profile_manager = BrowserProfileManager(BROWSER_PROFILES)
        self.rate_limiter = RateLimiter(config, logger)
        self.scraper = AmazonScraper(
            category, config, self.profile_manager, self.rate_limiter,
            self.proxy_manager, logger
        )
        self.processor = DataProcessor(logger, config.BASE_URL, config)
        self.robots_checker = RobotsPolicyChecker(config.BASE_URL, logger)

    def run(self) -> List[Product]:
        self.robots_checker.warn_if_disallowed(self.config.SEARCH_PATH)

        collected: Dict[str, Product] = {}
        page = 1
        pbar = tqdm(total=self.config.TARGET_ITEM_COUNT, desc="📥 Collecting products", unit="prod")

        # Phase 1: search results
        while len(collected) < self.config.TARGET_ITEM_COUNT and page <= self.config.MAX_PAGES:
            try:
                html = self.scraper.fetch_page(page)
            except MaxRetriesExceededError as exc:
                self.logger.error(f"❌ Stopping pagination: {exc}")
                break

            try:
                containers = self.processor.parse_listing_page(html)
            except PageParsingError as exc:
                self.logger.error(f"❌ Stopping pagination: {exc}")
                break

            if not containers:
                self.logger.warning(f"⚠️ No containers on page {page}; assuming end.")
                break

            new_this_page = 0
            for container in containers:
                product = self.processor.build_product(container)
                if product is None:
                    continue
                key = product.asin or product.product_url
                if key and key not in collected:
                    collected[key] = product
                    new_this_page += 1
                    pbar.update(1)
                if len(collected) >= self.config.TARGET_ITEM_COUNT:
                    break

            self.logger.info(
                f"📄 Page {page}: {len(containers)} containers, {new_this_page} new. "
                f"Total: {len(collected)}/{self.config.TARGET_ITEM_COUNT}."
            )

            if new_this_page == 0:
                self.logger.warning(f"⚠️ No new products on page {page}; stopping.")
                break

            page += 1
            if len(collected) < self.config.TARGET_ITEM_COUNT and page <= self.config.MAX_PAGES:
                self.rate_limiter.polite_delay()

        pbar.close()
        products = list(collected.values())[:self.config.TARGET_ITEM_COUNT]
        self.logger.info(f"✅ Collected {len(products)} unique products from search results.")

        # Phase 2: deep scrape detail pages (if enabled)
        if self.deep_scrape and products:
            self.logger.info("🔍 Starting deep scrape of detail pages...")
            detail_pbar = tqdm(total=len(products), desc="📄 Fetching details", unit="page")
            for idx, product in enumerate(products, 1):
                if not product.product_url or product.product_url == "N/A":
                    self.logger.warning(f"⏭️ Product {idx} has no URL; skipping detail.")
                    detail_pbar.update(1)
                    continue

                self.logger.info(f"🌐 Fetching detail page {idx}/{len(products)}: {product.product_url}")
                detail_html = self.scraper.fetch_detail_page(product.product_url)
                if detail_html:
                    self.processor.enrich_with_detail(product, detail_html)
                else:
                    self.logger.warning(f"⚠️ Could not fetch detail for {product.product_url}")

                detail_pbar.update(1)
                if idx < len(products):
                    self.rate_limiter.detail_delay()
            detail_pbar.close()

        return products


# ==========================================================================
# 12. LOGGING & CLI
# ==========================================================================

def configure_logging(log_file: str) -> logging.Logger:
    logger = logging.getLogger("AmazonScraper")
    logger.setLevel(logging.INFO)
    logger.propagate = False
    if logger.handlers:
        return logger

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    file_handler = RotatingFileHandler(log_file, maxBytes=5*1024*1024, backupCount=3, encoding="utf-8")
    file_handler.setLevel(logging.INFO)
    file_handler.setFormatter(formatter)
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    return logger


def slugify(text: str) -> str:
    slug = re.sub(r"[^a-zA-Z0-9]+", "_", text.strip().lower()).strip("_")
    return slug or "products"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="🚀 Amazon Universal Scraper v7 – Professional & Anti-Detection"
    )
    parser.add_argument("--category", "-c", type=str, default=None,
                        help="Product category/search term.")
    parser.add_argument("--target-count", "-n", type=int, default=100,
                        help="Number of unique products to collect (default: 100).")
    parser.add_argument("--output-dir", "-o", type=str, default="output",
                        help="Output directory.")
    parser.add_argument("--deep-scrape", action="store_true",
                        help="Enable deep scraping (adds dynamic detail columns).")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    category = args.category or input("🔍 Enter product category to scrape: ").strip()
    if not category:
        print("❌ Category is required.")
        sys.exit(1)

    config = ScraperConfig()
    config.TARGET_ITEM_COUNT = args.target_count

    logger = configure_logging(config.LOG_FILE)
    logger.info("=" * 70)
    logger.info(f"🚀 Amazon Scraper v7 starting for category: '{category}' (target {config.TARGET_ITEM_COUNT})")
    logger.info(f"🔧 Deep scrape: {args.deep_scrape}")
    logger.info("=" * 70)

    try:
        pipeline = AmazonScraperPipeline(category, config, logger, deep_scrape=args.deep_scrape)
        products = pipeline.run()
        unique_products = DataProcessor.deduplicate(products)

        if not unique_products:
            logger.error("❌ No products collected.")
            sys.exit(1)

        logger.info(f"✅ Scraping finished: {len(unique_products)} unique products.")

        # Determine detail keys if deep scrape enabled
        detail_keys = []
        if args.deep_scrape:
            all_keys: Set[str] = set()
            for p in unique_products:
                if p.detail_specs:
                    all_keys.update(p.detail_specs.keys())
            base_lower = {col.lower() for col in DataExporter.BASE_COLUMNS}
            detail_keys = sorted([k for k in all_keys if k.lower() not in base_lower])
            logger.info(f"📊 Found {len(detail_keys)} unique detail attributes: {', '.join(detail_keys[:10])}{'...' if len(detail_keys)>10 else ''}")

        # When deep-scrape is enabled, disable SQLite export
        include_sqlite = not args.deep_scrape

        exporter = DataExporter(
            output_dir=Path(args.output_dir),
            base_filename=slugify(category),
            logger=logger,
            detail_keys=detail_keys,
            include_sqlite=include_sqlite,
        )
        exported = exporter.export_all(unique_products)
        for fmt, path in exported.items():
            if path:
                logger.info(f"✅ {fmt.upper()} file ready: {path.resolve()}")
            else:
                logger.info(f"ℹ️ {fmt.upper()} export skipped.")

        logger.info("🎉 All exports completed successfully.")

    except KeyboardInterrupt:
        logger.warning("⚠️ Interrupted by user.")
        sys.exit(130)
    except ScraperError as exc:
        logger.error(f"❌ Scraper failure: {exc}")
        sys.exit(1)
    except Exception as exc:
        logger.exception(f"❌ Unhandled exception: {exc}")
        sys.exit(1)


if __name__ == "__main__":
    main()