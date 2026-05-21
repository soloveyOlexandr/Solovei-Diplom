"""
fetch_excel_docs.py — скрейпер офіційної документації Excel із support.microsoft.com.

Створює `backend/app/data/excel_docs.json` — масив чанків виду:
    {
      "id": "<lang>-<slug>-<chunk_idx>",
      "lang": "en" | "uk",
      "title": "Заголовок статті",
      "url": "https://support.microsoft.com/...",
      "section": "Підзаголовок (H2/H3) або ''",
      "content": "Текст чанка (до ~3200 символів)"
    }

Запуск із кореня backend/ (venv увімкнений):
    python -m scripts.fetch_excel_docs

Опції:
    --lang en,uk         Мови для скрейпу (за замовчуванням обидві)
    --max-pages 500      Ліміт сторінок на мову (захист від нескінченного краулу)
    --out <path>         Куди писати JSON (за замовчуванням app/data/excel_docs.json)
    --delay 0.5          Пауза між HTTP-запитами в секундах (щоб не DDoS'ити)

Після закінчення скрейпу запусти:
    python -m scripts.build_docs_index
щоб порахувати ембединги.
"""
from __future__ import annotations

import argparse
import json
import logging
import re
import sys
import time
from dataclasses import dataclass, asdict, field
from pathlib import Path
from typing import Iterable, List, Optional, Set, Tuple
from urllib.parse import urljoin, urlparse

import httpx
from bs4 import BeautifulSoup

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("fetch_excel_docs")

# ------------------------------------------------------------------
# Конфігурація
# ------------------------------------------------------------------

_BACKEND_DIR = Path(__file__).resolve().parent.parent
_DATA_DIR = _BACKEND_DIR / "app" / "data"
_DEFAULT_OUT = _DATA_DIR / "excel_docs.json"

# Стартові хаби — з них починаємо краул і з них експандимо посилання.
SEED_URLS = {
    "en": [
        "https://support.microsoft.com/en-us/excel",
        "https://support.microsoft.com/en-us/office/excel-for-windows-training-9bc05390-e94c-46af-a5b3-d7c22f6990bb",
        "https://support.microsoft.com/en-us/office/formulas-and-functions-294d9486-b332-48ed-b489-abe7d0f9eda9",
    ],
    "uk": [
        "https://support.microsoft.com/uk-ua/excel",
        "https://support.microsoft.com/uk-ua/office/excel-%D0%BD%D0%B0%D0%B2%D1%87%D0%B0%D0%BD%D0%BD%D1%8F-%D0%B4%D0%BB%D1%8F-windows-9bc05390-e94c-46af-a5b3-d7c22f6990bb",
    ],
}

# Дозволяємо краулити лише URL у цьому хості + з правильним language prefix.
ALLOWED_HOST = "support.microsoft.com"
LANG_PREFIX = {"en": "/en-us/", "uk": "/uk-ua/"}

# URL-фільтри: беремо лише сторінки Excel. Інші продукти Office (Word, Outlook,
# PowerPoint) нам не цікаві.
INCLUDE_KEYWORDS = ("excel", "workbook", "spreadsheet", "formul", "pivot", "chart",
                    "робоча-книга", "електронна-таблиця", "формул", "діаграм")

EXCLUDE_KEYWORDS = ("word", "outlook", "powerpoint", "onenote", "teams", "onedrive",
                    "sharepoint", "access-")  # "access-" ≈ MS Access product

# Межа розміру чанка у символах (~= 800 токенів при середній щільності Excel доки).
CHUNK_MAX_CHARS = 3200
CHUNK_MIN_CHARS = 300   # Коротші секції склеюємо з наступною
REQUEST_TIMEOUT = 20.0
USER_AGENT = (
    "Mozilla/5.0 (compatible; ExcelAIAssistant-DocsBot/1.0; "
    "+https://github.com/sashasol204/excel-ai-assistant)"
)


# ------------------------------------------------------------------
# Допоміжні структури
# ------------------------------------------------------------------

@dataclass
class DocChunk:
    id: str
    lang: str
    title: str
    url: str
    section: str
    content: str


@dataclass
class CrawlStats:
    fetched: int = 0
    failed: int = 0
    skipped: int = 0
    chunks: int = 0
    per_lang: dict = field(default_factory=dict)


# ------------------------------------------------------------------
# URL-фільтри
# ------------------------------------------------------------------

def _is_allowed(url: str, lang: str) -> bool:
    """True, якщо URL коректно вказує на Excel-матеріал правильною мовою."""
    try:
        parsed = urlparse(url)
    except Exception:
        return False

    if parsed.netloc and parsed.netloc.lower() != ALLOWED_HOST:
        return False

    path = parsed.path.lower()
    if not path.startswith(LANG_PREFIX[lang]):
        return False

    # Виключаємо продукти інші за Excel
    if any(kw in path for kw in EXCLUDE_KEYWORDS):
        return False

    # Включаємо або за очевидним keyword, або якщо це Excel-хаб/training.
    if "/excel" in path or "/office/excel" in path:
        return True
    if any(kw in path for kw in INCLUDE_KEYWORDS):
        return True

    return False


def _normalize_url(url: str) -> str:
    """Відкинути фрагменти (#...) та тракаючий слеш."""
    parsed = urlparse(url)
    clean = parsed._replace(fragment="", query="").geturl()
    return clean.rstrip("/")


# ------------------------------------------------------------------
# HTML → структуровані чанки
# ------------------------------------------------------------------

def _extract_title(soup: BeautifulSoup) -> str:
    for sel in ("h1", "title"):
        tag = soup.find(sel)
        if tag and tag.get_text(strip=True):
            return tag.get_text(strip=True)
    return ""


def _clean_text(text: str) -> str:
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def _main_article(soup: BeautifulSoup) -> Optional[BeautifulSoup]:
    """
    Support.microsoft.com загортає контент у кілька контейнерів. Пробуємо кілька
    селекторів, fallback — <main> / <body>.
    """
    for sel in ("#supArticleContent", "main article", "article", "main", "#main"):
        node = soup.select_one(sel)
        if node:
            return node
    return soup.body or soup


def _iter_sections(article: BeautifulSoup) -> Iterable[Tuple[str, str]]:
    """
    Ітератор (section_heading, block_text) по статті.
    Групуємо все, що йде після h2/h3, поки не трапиться наступний заголовок.
    """
    current_heading = ""
    buffer: List[str] = []

    def flush() -> Iterable[Tuple[str, str]]:
        nonlocal buffer
        if buffer:
            text = _clean_text(" ".join(buffer))
            buffer = []
            if text:
                yield current_heading, text

    # Ітеруємось по прямих дочірніх тегах, а не по всіх вкладених — бо інакше
    # будемо дублювати текст.
    for el in article.descendants:
        name = getattr(el, "name", None)
        if not name:
            continue

        if name in ("script", "style", "noscript"):
            continue

        if name in ("h2", "h3", "h4"):
            yield from flush()
            current_heading = _clean_text(el.get_text(" ", strip=True))
            continue

        if name in ("p", "li"):
            txt = _clean_text(el.get_text(" ", strip=True))
            if txt:
                # list items префіксуємо "•", щоб LLM бачив структуру
                if name == "li":
                    txt = f"• {txt}"
                buffer.append(txt)

    yield from flush()


def _chunk_sections(
    sections: Iterable[Tuple[str, str]],
    *,
    max_chars: int = CHUNK_MAX_CHARS,
    min_chars: int = CHUNK_MIN_CHARS,
) -> List[Tuple[str, str]]:
    """
    Склеює короткі секції в чанки до max_chars. Повертає [(heading, text), ...].
    """
    chunks: List[Tuple[str, str]] = []
    cur_head = ""
    cur_text: List[str] = []
    cur_len = 0

    def flush():
        nonlocal cur_head, cur_text, cur_len
        if cur_text:
            chunks.append((cur_head, " ".join(cur_text).strip()))
            cur_head = ""
            cur_text = []
            cur_len = 0

    for heading, text in sections:
        if not text:
            continue

        # Довгу секцію розбиваємо на під-чанки за реченнями
        if len(text) > max_chars:
            flush()
            parts = _split_long_text(text, max_chars)
            for part in parts:
                chunks.append((heading, part))
            continue

        if cur_text and (cur_len + len(text) > max_chars or heading != cur_head):
            # Якщо поточний чанк уже помітний — закриваємо і починаємо новий
            if cur_len >= min_chars:
                flush()

        if not cur_text:
            cur_head = heading
        cur_text.append(text)
        cur_len += len(text) + 1

    flush()
    return chunks


def _split_long_text(text: str, max_chars: int) -> List[str]:
    """Поділ довгого тексту на чанки за реченнями."""
    sentences = re.split(r"(?<=[.!?])\s+", text)
    parts: List[str] = []
    buf: List[str] = []
    buf_len = 0
    for s in sentences:
        if buf_len + len(s) > max_chars and buf:
            parts.append(" ".join(buf))
            buf = [s]
            buf_len = len(s)
        else:
            buf.append(s)
            buf_len += len(s) + 1
    if buf:
        parts.append(" ".join(buf))
    return parts


def _slug_from_url(url: str) -> str:
    """Стабільний id-friendly slug з URL."""
    path = urlparse(url).path.rstrip("/")
    slug = path.rsplit("/", 1)[-1]
    # Обрізаємо GUID-суфікси виду -294d9486-b332-48ed-...
    slug = re.sub(
        r"-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$",
        "",
        slug,
    )
    slug = re.sub(r"[^a-z0-9а-яіїєґ\-]+", "-", slug.lower())
    return slug.strip("-")[:80] or "page"


def _collect_links(soup: BeautifulSoup, base_url: str, lang: str) -> List[str]:
    out: List[str] = []
    for a in soup.find_all("a", href=True):
        href = a.get("href")
        if not href or href.startswith(("#", "mailto:", "javascript:")):
            continue
        abs_url = _normalize_url(urljoin(base_url, href))
        if _is_allowed(abs_url, lang):
            out.append(abs_url)
    return out


# ------------------------------------------------------------------
# Crawler
# ------------------------------------------------------------------

class DocsCrawler:
    def __init__(self, *, delay: float, max_pages_per_lang: int, client: httpx.Client):
        self.delay = delay
        self.max_pages_per_lang = max_pages_per_lang
        self.client = client

    def crawl(self, lang: str) -> List[DocChunk]:
        seeds = SEED_URLS.get(lang, [])
        if not seeds:
            logger.warning("[%s] Немає seed-URL — пропускаю", lang)
            return []

        visited: Set[str] = set()
        queue: List[str] = [_normalize_url(u) for u in seeds]
        results: List[DocChunk] = []
        fetched = 0

        while queue and fetched < self.max_pages_per_lang:
            url = queue.pop(0)
            if url in visited:
                continue
            visited.add(url)

            html = self._fetch(url)
            if html is None:
                continue

            fetched += 1
            soup = BeautifulSoup(html, "html.parser")

            title = _extract_title(soup)
            if not title:
                logger.debug("[%s] Немає <h1> у %s — пропускаю", lang, url)
                continue

            article = _main_article(soup)
            if article is None:
                continue

            sections = list(_iter_sections(article))
            chunks = _chunk_sections(sections)

            slug = _slug_from_url(url)
            for idx, (heading, text) in enumerate(chunks):
                if len(text) < 120:
                    continue  # надто коротко, швидше за все навігація
                results.append(DocChunk(
                    id=f"{lang}-{slug}-{idx:03d}",
                    lang=lang,
                    title=title,
                    url=url,
                    section=heading,
                    content=text,
                ))

            # Експанд лінків з цієї сторінки
            for link in _collect_links(soup, url, lang):
                if link not in visited:
                    queue.append(link)

            if fetched % 10 == 0:
                logger.info(
                    "[%s] Прогрес: fetched=%d, queue=%d, chunks=%d",
                    lang, fetched, len(queue), len(results),
                )

            time.sleep(self.delay)

        logger.info(
            "[%s] Готово: %d сторінок → %d чанків",
            lang, fetched, len(results),
        )
        return results

    def _fetch(self, url: str) -> Optional[str]:
        try:
            r = self.client.get(url, follow_redirects=True, timeout=REQUEST_TIMEOUT)
            if r.status_code != 200:
                logger.debug("HTTP %s для %s", r.status_code, url)
                return None
            ctype = r.headers.get("content-type", "")
            if "text/html" not in ctype:
                return None
            return r.text
        except Exception as e:
            logger.debug("Помилка fetch %s: %s", url, e)
            return None


# ------------------------------------------------------------------
# Main
# ------------------------------------------------------------------

def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Скрейпер Excel-документації з support.microsoft.com")
    parser.add_argument("--lang", default="en,uk", help="Мови через кому: en,uk")
    parser.add_argument("--max-pages", type=int, default=500, help="Ліміт сторінок на мову")
    parser.add_argument("--out", default=str(_DEFAULT_OUT), help="Куди писати JSON")
    parser.add_argument("--delay", type=float, default=0.5, help="Затримка між запитами, сек")
    args = parser.parse_args(argv)

    langs = [l.strip() for l in args.lang.split(",") if l.strip()]
    unknown = [l for l in langs if l not in SEED_URLS]
    if unknown:
        logger.error("Невідомі мови: %s. Доступно: %s", unknown, list(SEED_URLS))
        return 2

    out_path = Path(args.out).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)

    logger.info("Починаю скрейп мов=%s, max_pages=%d → %s", langs, args.max_pages, out_path)

    all_chunks: List[DocChunk] = []
    stats = CrawlStats()

    headers = {"User-Agent": USER_AGENT, "Accept-Language": "uk,en;q=0.8"}
    with httpx.Client(headers=headers, timeout=REQUEST_TIMEOUT) as client:
        crawler = DocsCrawler(
            delay=args.delay,
            max_pages_per_lang=args.max_pages,
            client=client,
        )
        for lang in langs:
            chunks = crawler.crawl(lang)
            all_chunks.extend(chunks)
            stats.per_lang[lang] = len(chunks)

    stats.chunks = len(all_chunks)
    logger.info("Загалом чанків: %d (%s)", stats.chunks, stats.per_lang)

    if not all_chunks:
        logger.error("Нічого не скачано — файл НЕ перезаписую, щоб не втратити попередню версію")
        return 1

    payload = [asdict(c) for c in all_chunks]
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    logger.info("Записано %d чанків у %s", len(payload), out_path)

    # Підказка
    logger.info(
        "Далі виконай: python -m scripts.build_docs_index "
        "(порахує ембединги для DocsStore)"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
