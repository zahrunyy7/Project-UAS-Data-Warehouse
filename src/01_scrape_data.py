"""HTML Web Scraping script for Specialty Coffee Reviews (CoffeeReview.com).

Scrapes paginated coffee review cards from https://www.coffeereview.com/review/
using requests + BeautifulSoup4 with polite delays, retry backoff, and raw persistence
to data/raw/dataset_raw.csv.
"""

from __future__ import annotations

import datetime as dt
import logging
import re
import time
from pathlib import Path
from typing import Any

import bs4
import pandas as pd
import requests

BASE_DIR = Path(__file__).resolve().parent.parent
RAW_OUT_PATH = BASE_DIR / "data" / "raw" / "dataset_raw.csv"

BASE_REVIEW_URL = "https://www.coffeereview.com/review/"
TARGET_PAGES = 25  # 20 reviews/page -> ~500 raw records

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
logger = logging.getLogger(__name__)


def fetch_html_with_retry(
    url: str,
    max_retries: int = 3,
    backoff_seconds: float = 1.5,
    timeout: int = 25,
) -> str:
    """Fetch HTML page with exponential backoff retry."""
    last_exc: Exception | None = None
    for attempt in range(1, max_retries + 1):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=timeout)
            resp.raise_for_status()
            return resp.text
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            wait_s = backoff_seconds * (2 ** (attempt - 1))
            logger.warning(
                "Attempt %d/%d failed for %s: %s. Retrying in %.1fs...",
                attempt,
                max_retries,
                url,
                exc,
                wait_s,
            )
            if attempt < max_retries:
                time.sleep(wait_s)
    raise RuntimeError(f"Failed to fetch {url} after {max_retries} attempts: {last_exc}")


def parse_review_cards(html_text: str, page_num: int, scraped_at: str) -> list[dict[str, Any]]:
    """Parse div.review-template cards from a single listing page."""
    soup = bs4.BeautifulSoup(html_text, "lxml")
    cards = soup.select("div.review-template")
    records: list[dict[str, Any]] = []

    for card in cards:
        rating_el = card.select_one("span.review-template-rating")
        roaster_el = card.select_one("p.review-roaster a") or card.select_one("p.review-roaster")
        title_el = card.select_one("h2.review-title a") or card.select_one("h2.review-title")
        col3_el = card.select_one("div.row-1 div.col-3")
        col4_link = card.select_one("div.row-1 div.col-4 a")
        desc_el = card.select_one("div.row-2 p")

        review_url = title_el.get("href", "").strip() if title_el and title_el.has_attr("href") else ""
        slug_match = re.search(r"/review/([^/]+)/?$", review_url)
        review_slug = slug_match.group(1) if slug_match else ""

        review_date_raw = ""
        price_raw = ""
        if col3_el:
            col3_text = col3_el.get_text(" | ", strip=True)
            m_date = re.search(r"Review Date:\s*\|\s*([^|]+)", col3_text)
            if m_date:
                review_date_raw = m_date.group(1).strip()
            m_price = re.search(r"Price:\s*\|\s*(.+)$", col3_text)
            if m_price:
                price_raw = m_price.group(1).strip()

        records.append(
            {
                "source_page": page_num,
                "review_slug": review_slug,
                "review_url": review_url,
                "rating_raw": rating_el.get_text(strip=True) if rating_el else "",
                "roaster_name_raw": roaster_el.get_text(strip=True) if roaster_el else "",
                "coffee_name_raw": title_el.get_text(strip=True) if title_el else "",
                "review_date_raw": review_date_raw,
                "price_raw": price_raw,
                "roaster_url": col4_link.get("href", "").strip() if col4_link else "",
                "blind_assessment_raw": desc_el.get_text(" ", strip=True) if desc_el else "",
                "scraped_at_utc": scraped_at,
            }
        )
    return records


def main() -> None:
    """Scrape TARGET_PAGES pages from CoffeeReview.com and save raw CSV."""
    all_records: list[dict[str, Any]] = []
    scraped_at = dt.datetime.now(dt.timezone.utc).isoformat()

    for page_num in range(1, TARGET_PAGES + 1):
        url = BASE_REVIEW_URL if page_num == 1 else f"{BASE_REVIEW_URL}page/{page_num}/"
        if page_num > 1:
            time.sleep(0.45)  # Polite rate-limiting
        html_text = fetch_html_with_retry(url)
        page_rows = parse_review_cards(html_text, page_num, scraped_at)
        logger.info("Page %02d/%02d: extracted %d review cards.", page_num, TARGET_PAGES, len(page_rows))
        if not page_rows:
            logger.warning("No review cards on page %d; stopping pagination.", page_num)
            break
        all_records.extend(page_rows)

    if not all_records:
        raise RuntimeError("Scraping returned 0 coffee reviews.")

    RAW_OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    df_raw = pd.DataFrame(all_records)
    df_raw.to_csv(RAW_OUT_PATH, index=False, encoding="utf-8-sig")
    logger.info(
        "Saved %d raw coffee review records (%d columns) to %s",
        len(df_raw),
        len(df_raw.columns),
        RAW_OUT_PATH,
    )


if __name__ == "__main__":
    main()
