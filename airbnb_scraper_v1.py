"""
Airbnb Listing Scraper
======================
Scrapes Airbnb listings for any city / country and exports to Excel (.xlsx).

Approach
--------
1. Navigate Airbnb search results using Playwright (headless Chromium).
2. Extract listing URLs from search-result pages (handles pagination).
3. Visit each listing and pull structured data from:
      a) embedded JSON (script tags)  — preferred, most reliable
      b) DOM selectors               — fallback
4. De-duplicate and export results to a formatted Excel workbook.

Usage
-----
    python airbnb_scraper.py --city "Paris" --country "France"
    python airbnb_scraper.py --city "London" --country "United Kingdom" --max-pages 5
    python airbnb_scraper.py --city "Marrakech" --country "Morocco" --headed
"""

import asyncio
import json
import re
import argparse
import logging
import os
from datetime import datetime
from urllib.parse import quote, urljoin

from playwright.async_api import async_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("airbnb_scraper")

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
BASE_URL = "https://www.airbnb.com"
ITEMS_PER_PAGE = 18  # Airbnb shows 18 results per page


# ===========================================================================
# Scraper
# ===========================================================================
class AirbnbScraper:
    """Scrapes Airbnb search results and individual listing details."""

    def __init__(
        self,
        city: str,
        country: str,
        max_pages: int = 15,
        headless: bool = True,
    ):
        self.city = city
        self.country = country
        self.max_pages = max_pages
        self.headless = headless
        self.listings: list[dict] = []
        self.seen_ids: set[str] = set()

    # ----- URL helpers -----------------------------------------------------

    def _search_url(self, page_num: int = 1) -> str:
        """Build Airbnb search URL for the target location + page."""
        location = f"{self.city}, {self.country}"
        url = f"{BASE_URL}/s/{quote(location)}/homes"
        if page_num > 1:
            offset = (page_num - 1) * ITEMS_PER_PAGE
            url += f"?items_offset={offset}&section_offset=3"
        return url

    @staticmethod
    def _listing_id_from_url(url: str) -> str | None:
        """Extract the numeric listing ID from an Airbnb URL."""
        m = re.search(r"/rooms/(\d+)", url)
        return m.group(1) if m else None

    # ----- JSON helpers ----------------------------------------------------

    @staticmethod
    def _find_in_json(data, key: str, results: list | None = None) -> list:
        """Recursively find ALL values for *key* in deeply-nested JSON."""
        if results is None:
            results = []
        if isinstance(data, dict):
            for k, v in data.items():
                if k == key:
                    results.append(v)
                AirbnbScraper._find_in_json(v, key, results)
        elif isinstance(data, list):
            for item in data:
                AirbnbScraper._find_in_json(item, key, results)
        return results

    async def _extract_page_json(self, page) -> dict | None:
        """Try to extract the large JSON blob embedded in a page."""
        # Strategy 1: <script id="data-deferred-state-0">
        for script_id in [
            "data-deferred-state-0",
            "data-deferred-state",
            "data-state",
        ]:
            try:
                el = await page.query_selector(f"script#{script_id}")
                if el:
                    raw = await el.inner_text()
                    if raw and len(raw) > 100:
                        return json.loads(raw)
            except Exception:
                pass

        # Strategy 2: window.__NEXT_DATA__
        try:
            ndata = await page.evaluate("() => window.__NEXT_DATA__")
            if ndata:
                return ndata
        except Exception:
            pass

        return None

    # ----- Browser setup ---------------------------------------------------

    async def _launch_browser(self, playwright):
        """Launch Chromium with stealth-ish settings."""
        browser = await playwright.chromium.launch(
            headless=self.headless,
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-sandbox",
            ],
        )
        context = await browser.new_context(
            viewport={"width": 1920, "height": 1080},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            locale="en-US",
        )
        # Hide the navigator.webdriver flag
        await context.add_init_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
        )
        return browser, context

    # ----- Popup / cookie handling -----------------------------------------

    async def _dismiss_popups(self, page):
        """Click away cookie-consent banners and modals if present."""
        selectors_to_dismiss = [
            'button[data-testid="accept-btn"]',        # cookie consent
            'button:has-text("OK")',
            'button:has-text("Got it")',
            'button:has-text("Accept")',
            'button:has-text("Close")',
            'button[aria-label="Close"]',
        ]
        for sel in selectors_to_dismiss:
            try:
                btn = await page.query_selector(sel)
                if btn and await btn.is_visible():
                    await btn.click()
                    await page.wait_for_timeout(500)
            except Exception:
                pass

    # ----- Scroll helper ---------------------------------------------------

    async def _scroll_page(self, page, scrolls: int = 5, delay: int = 1000):
        """Scroll down to trigger lazy-loaded content."""
        for _ in range(scrolls):
            await page.evaluate("window.scrollBy(0, window.innerHeight)")
            await page.wait_for_timeout(delay)

    # ----- Search-result scraping ------------------------------------------

    async def _collect_listing_urls(self, context) -> list[str]:
        """Paginate through search results and return unique listing URLs."""
        all_urls: list[str] = []
        page = await context.new_page()

        for pg in range(1, self.max_pages + 1):
            url = self._search_url(pg)
            log.info(f"Search page {pg}: {url}")

            # Load the page (try networkidle first, fall back to DOM)
            try:
                await page.goto(url, wait_until="networkidle", timeout=60_000)
            except Exception:
                try:
                    await page.goto(url, wait_until="domcontentloaded", timeout=60_000)
                    await page.wait_for_timeout(5000)
                except Exception as e:
                    log.warning(f"Could not load search page {pg}: {e}")
                    break

            # Dismiss popups on first page
            if pg == 1:
                await self._dismiss_popups(page)

            # Scroll to load all cards
            await self._scroll_page(page, scrolls=6)

            # ---- Extract listing links from the DOM ----
            links = await page.query_selector_all('a[href*="/rooms/"]')
            new_count = 0
            for link in links:
                href = await link.get_attribute("href")
                if not href or "/rooms/" not in href:
                    continue
                full_url = urljoin(BASE_URL, href.split("?")[0])
                lid = self._listing_id_from_url(full_url)
                if lid and lid not in self.seen_ids:
                    self.seen_ids.add(lid)
                    all_urls.append(full_url)
                    new_count += 1

            log.info(f"  Found {new_count} new listings  (total so far: {len(all_urls)})")

            if new_count == 0:
                log.info("  No new listings — stopping pagination.")
                break

            # Check for a Next-page button
            next_btn = await page.query_selector('a[aria-label="Next"]')
            if not next_btn:
                log.info("  No 'Next' button — last page reached.")
                break

        await page.close()
        return all_urls

    # ----- Individual listing scraping -------------------------------------

    async def _scrape_listing(self, context, url: str) -> dict:
        """Scrape one listing page and return a dict of fields."""
        page = await context.new_page()
        data = {
            "url": url,
            "title": "",
            "price_per_night": "",
            "airbnb_service_fee": "",
            "ratings": "",
            "num_reviews": "",
            "reviews": "",
            "description": "",
            "address": "",
        }

        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=45_000)
            await page.wait_for_timeout(3000)
            await self._dismiss_popups(page)
            await self._scroll_page(page, scrolls=3)

            # --- Try embedded JSON first (more reliable) ---
            json_data = await self._extract_page_json(page)
            if json_data:
                self._fill_from_json(data, json_data)

            # --- Fill missing fields from DOM ---
            await self._fill_from_dom(data, page)

            # --- Reviews (always needs DOM interaction for modal) ---
            if not data["reviews"]:
                data["reviews"] = await self._extract_reviews(page)

            log.info(f"  OK  {data['title'][:70]}")

        except Exception as e:
            log.error(f"  FAIL  {url}: {e}")
        finally:
            await page.close()

        return data

    # ----- JSON-based extraction -------------------------------------------

    def _fill_from_json(self, data: dict, json_data: dict):
        """Attempt to populate *data* dict from the embedded JSON blob."""
        try:
            # Title
            titles = self._find_in_json(json_data, "title")
            for t in titles:
                if isinstance(t, str) and len(t) > 5:
                    data["title"] = t
                    break

            # Price (look for priceString / price / discountedPrice)
            for key in ("priceString", "price", "discountedPrice", "originalPrice"):
                prices = self._find_in_json(json_data, key)
                for p in prices:
                    if isinstance(p, str) and any(c.isdigit() for c in p):
                        data["price_per_night"] = data["price_per_night"] or p
                        break
                    elif isinstance(p, (int, float)):
                        data["price_per_night"] = data["price_per_night"] or str(p)
                        break

            # Service fee
            for key in ("priceItems", "priceDetails"):
                items = self._find_in_json(json_data, key)
                for item_list in items:
                    if isinstance(item_list, list):
                        for item in item_list:
                            if isinstance(item, dict):
                                label = item.get("title", "") or item.get("label", "")
                                if "service fee" in label.lower():
                                    amt = item.get("priceString") or item.get("total", {}).get("amountFormatted", "")
                                    if amt:
                                        data["airbnb_service_fee"] = amt

            # Rating
            for key in ("ratingValue", "avgRating", "guestSatisfactionOverall"):
                vals = self._find_in_json(json_data, key)
                for v in vals:
                    if v and str(v).replace(".", "", 1).isdigit():
                        data["ratings"] = str(v)
                        break
                if data["ratings"]:
                    break

            # Review count
            for key in ("reviewCount", "visibleReviewCount", "reviewsCount"):
                vals = self._find_in_json(json_data, key)
                for v in vals:
                    if v and str(v).isdigit():
                        data["num_reviews"] = str(v)
                        break
                if data["num_reviews"]:
                    break

            # Description
            for key in ("htmlDescription", "description"):
                descs = self._find_in_json(json_data, key)
                for d in descs:
                    if isinstance(d, dict):
                        d = d.get("htmlText", "") or d.get("value", "")
                    if isinstance(d, str) and len(d) > 30:
                        # Strip HTML tags
                        clean = re.sub(r"<[^>]+>", " ", d)
                        clean = re.sub(r"\s+", " ", clean).strip()
                        data["description"] = clean
                        break
                if data["description"]:
                    break

            # Address / Location
            for key in ("locationTitle", "location", "city", "address"):
                vals = self._find_in_json(json_data, key)
                for v in vals:
                    if isinstance(v, str) and len(v) > 3:
                        data["address"] = v
                        break
                if data["address"]:
                    break

            # Reviews from JSON (may be partial)
            review_objs = self._find_in_json(json_data, "reviews")
            review_texts = []
            for obj in review_objs:
                if isinstance(obj, list):
                    for rev in obj:
                        if isinstance(rev, dict):
                            comment = rev.get("comments", "") or rev.get("comment", "") or rev.get("reviewText", "")
                            if not comment:
                                continue
                            nights = ""
                            for nk in ("lengthOfStay", "nightsStayed", "duration"):
                                if nk in rev:
                                    nights = str(rev[nk])
                                    break
                            entry = comment.strip()
                            if nights:
                                entry += f" [{nights} night(s)]"
                            review_texts.append(entry)

            if review_texts:
                data["reviews"] = " ||| ".join(review_texts)

        except Exception as e:
            log.debug(f"JSON extraction error: {e}")

    # ----- DOM-based extraction (fallback) ---------------------------------

    async def _fill_from_dom(self, data: dict, page):
        """Fill any still-empty fields using DOM selectors."""

        # --- Title ---
        if not data["title"]:
            data["title"] = await self._safe_text(page, "h1")

        # --- Price per night ---
        if not data["price_per_night"]:
            data["price_per_night"] = await self._dom_price(page)

        # --- Service fee ---
        if not data["airbnb_service_fee"]:
            data["airbnb_service_fee"] = await self._dom_service_fee(page)

        # --- Ratings ---
        if not data["ratings"]:
            data["ratings"] = await self._dom_rating(page)

        # --- Review count ---
        if not data["num_reviews"]:
            data["num_reviews"] = await self._dom_review_count(page)

        # --- Description ---
        if not data["description"]:
            data["description"] = await self._dom_description(page)

        # --- Address ---
        if not data["address"]:
            data["address"] = await self._dom_address(page)

    # ~~ DOM helpers ~~

    async def _safe_text(self, page, selector: str, default: str = "") -> str:
        """Safely get inner text of the first match for *selector*."""
        try:
            el = await page.query_selector(selector)
            if el:
                return (await el.inner_text()).strip()
        except Exception:
            pass
        return default

    async def _dom_price(self, page) -> str:
        """Extract the displayed nightly price from the DOM."""
        # Multiple possible selectors (Airbnb changes these)
        for sel in [
            '[data-testid="price-element"]',
            'span._tyxjp1',
            'span._1y74zjx',
            'div._1jo4hgw span',
        ]:
            text = await self._safe_text(page, sel)
            if text and any(c.isdigit() for c in text):
                return text

        # Broad: first <span> that looks like a currency amount
        try:
            spans = await page.query_selector_all("span")
            for span in spans:
                t = (await span.inner_text()).strip()
                if re.match(r"^[\$\€\£\¥\₹][,\d]+", t):
                    return t
        except Exception:
            pass
        return ""

    async def _dom_service_fee(self, page) -> str:
        """Try to find the Airbnb service fee in the price breakdown."""
        try:
            all_elements = await page.query_selector_all("div, span, li, button")
            for el in all_elements:
                text = (await el.inner_text()).strip()
                if "service fee" in text.lower():
                    m = re.search(r"[\$\€\£\¥\₹][,\d]+(?:\.\d{2})?", text)
                    if m:
                        return m.group(0)
        except Exception:
            pass
        return ""

    async def _dom_rating(self, page) -> str:
        """Extract the overall rating number from the DOM."""
        # aria-label based
        try:
            spans = await page.query_selector_all("span")
            for span in spans:
                aria = await span.get_attribute("aria-label") or ""
                if "rating" in aria.lower():
                    m = re.search(r"(\d+\.?\d*)", aria)
                    if m:
                        return m.group(1)
        except Exception:
            pass
        # data-testid based
        for sel in [
            '[data-testid="pdp-reviews-highlight-banner-host-rating"]',
            'span._12si43g',
        ]:
            text = await self._safe_text(page, sel)
            if text:
                m = re.search(r"(\d+\.?\d*)", text)
                if m:
                    return m.group(1)
        return ""

    async def _dom_review_count(self, page) -> str:
        """Extract the review count from visible text."""
        try:
            elements = await page.query_selector_all("button, a, span, h2")
            for el in elements:
                text = (await el.inner_text()).strip()
                m = re.search(r"(\d[\d,]*)\s*reviews?", text, re.I)
                if m:
                    return m.group(1).replace(",", "")
        except Exception:
            pass
        return ""

    async def _dom_description(self, page) -> str:
        """Extract the listing description, expanding 'Show more' if needed."""
        # Click "Show more" / "Read more" for description
        try:
            for btn in await page.query_selector_all("button"):
                label = (await btn.inner_text()).strip().lower()
                if label in ("show more", "read more"):
                    await btn.click()
                    await page.wait_for_timeout(1500)
                    break
        except Exception:
            pass

        for sel in [
            '[data-section-id="DESCRIPTION_DEFAULT"]',
            '[data-section-id="DESCRIPTION"]',
        ]:
            text = await self._safe_text(page, sel)
            if text and len(text) > 30:
                return text

        return ""

    async def _dom_address(self, page) -> str:
        """Extract the address / location line from the DOM."""
        for sel in [
            '[data-section-id="LOCATION_DEFAULT"] span',
            '[data-section-id="LOCATION_DEFAULT"] h2',
            '[data-section-id="LOCATION"] span',
        ]:
            text = await self._safe_text(page, sel)
            if text and len(text) > 3:
                return text

        # Fallback to city, country
        return f"{self.city}, {self.country}"

    # ----- Review extraction (always DOM — needs modal interaction) --------

    async def _extract_reviews(self, page) -> str:
        """Open the reviews modal, scroll, and extract review text + nights."""
        reviews: list[str] = []
        try:
            # Find and click "Show all … reviews" button
            buttons = await page.query_selector_all("button")
            clicked = False
            for btn in buttons:
                text = (await btn.inner_text()).strip()
                if re.search(r"show all.*\d+.*review", text, re.I):
                    await btn.click()
                    await page.wait_for_timeout(3000)
                    clicked = True
                    break

            if not clicked:
                return ""

            # A modal / dialog should now be open
            modal = await page.query_selector('[role="dialog"]')
            container = modal if modal else page

            # Scroll inside the modal to load more reviews
            if modal:
                for _ in range(8):
                    try:
                        await modal.evaluate("el => el.scrollBy(0, 1000)")
                    except Exception:
                        await page.evaluate(
                            "(el) => el.scrollBy(0, 1000)", modal
                        )
                    await page.wait_for_timeout(800)

            # Gather review blocks
            review_els = await container.query_selector_all(
                '[data-review-id], [role="listitem"]'
            )
            if not review_els:
                review_els = await container.query_selector_all(
                    'div[class*="review"], li[class*="review"]'
                )

            for rev_el in review_els[:30]:  # cap at 30 reviews
                review_text = ""
                nights_stayed = ""

                # Get the longest span (likely the review body)
                try:
                    spans = await rev_el.query_selector_all("span")
                    for span in spans:
                        t = (await span.inner_text()).strip()
                        if len(t) > len(review_text):
                            review_text = t
                except Exception:
                    pass

                # Find "X night(s)" info
                try:
                    full_text = (await rev_el.inner_text()).strip()
                    m = re.search(r"(\d+)\s*nights?", full_text, re.I)
                    if m:
                        nights_stayed = f"{m.group(1)} night(s)"
                except Exception:
                    pass

                if review_text and len(review_text) > 15:
                    entry = review_text
                    if nights_stayed:
                        entry += f" [{nights_stayed}]"
                    reviews.append(entry)

            # Close the modal
            try:
                close_btn = await page.query_selector(
                    'button[aria-label="Close"], [role="dialog"] button:first-child'
                )
                if close_btn:
                    await close_btn.click()
            except Exception:
                pass

        except Exception as e:
            log.debug(f"Review extraction error: {e}")

        return " ||| ".join(reviews)

    # ----- Main entry point ------------------------------------------------

    async def run(self) -> list[dict]:
        """Execute the full scrape pipeline and return collected listings."""
        log.info(f"Target: {self.city}, {self.country}")
        log.info(f"Max search pages: {self.max_pages}  |  Headless: {self.headless}")

        async with async_playwright() as pw:
            browser, context = await self._launch_browser(pw)

            try:
                # ---- Phase 1: collect listing URLs ----
                log.info("=" * 60)
                log.info("PHASE 1  —  Collecting listing URLs from search results")
                log.info("=" * 60)
                urls = await self._collect_listing_urls(context)
                log.info(f"Total unique listings found: {len(urls)}")

                if not urls:
                    log.warning(
                        "No listings found. Double-check the city/country spelling "
                        "and make sure Airbnb has listings there."
                    )
                    return []

                # ---- Phase 2: scrape each listing ----
                log.info("=" * 60)
                log.info("PHASE 2  —  Scraping individual listing pages")
                log.info("=" * 60)
                for idx, listing_url in enumerate(urls, 1):
                    log.info(f"[{idx}/{len(urls)}]  {listing_url}")
                    listing_data = await self._scrape_listing(context, listing_url)
                    self.listings.append(listing_data)
                    # Polite delay between requests
                    await asyncio.sleep(2)

            finally:
                await browser.close()

        # De-duplicate (by URL, just in case)
        seen = set()
        unique = []
        for item in self.listings:
            if item["url"] not in seen:
                seen.add(item["url"])
                unique.append(item)
        self.listings = unique

        log.info(f"Scraping complete — {len(self.listings)} unique listings collected.")
        return self.listings


# ===========================================================================
# Excel export
# ===========================================================================

def export_to_excel(listings: list[dict], city: str, country: str) -> str:
    """Write scraped listings to a nicely formatted .xlsx file."""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_city = re.sub(r"[^\w\-]", "_", city)
    safe_country = re.sub(r"[^\w\-]", "_", country)
    filename = f"airbnb_{safe_city}_{safe_country}_{timestamp}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Airbnb Listings"

    # ---- Headers ----
    headers = [
        "URL",
        "Title",
        "Price per Night",
        "Airbnb Service Fee",
        "Ratings",
        "Number of Reviews",
        "Reviews (text + nights stayed)",
        "Description",
        "Address",
    ]
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="FF5A5F", end_color="FF5A5F", fill_type="solid")

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # ---- Data rows ----
    field_map = [
        "url",
        "title",
        "price_per_night",
        "airbnb_service_fee",
        "ratings",
        "num_reviews",
        "reviews",
        "description",
        "address",
    ]
    for row_num, listing in enumerate(listings, 2):
        for col, field in enumerate(field_map, 1):
            ws.cell(row=row_num, column=col, value=listing.get(field, ""))

    # ---- Column widths ----
    preferred_widths = [50, 40, 18, 18, 10, 14, 80, 80, 40]
    for i, w in enumerate(preferred_widths, 1):
        ws.column_dimensions[chr(64 + i)].width = w

    # Freeze header row
    ws.freeze_panes = "A2"

    wb.save(filename)
    log.info(f"Excel file saved → {filename}")
    return filename


# ===========================================================================
# CLI entry point
# ===========================================================================

def main():
    parser = argparse.ArgumentParser(
        description="Scrape Airbnb listings for any city / country → Excel file."
    )
    parser.add_argument(
        "--city",
        required=True,
        help='City or neighbourhood name, e.g. "Paris", "Brooklyn"',
    )
    parser.add_argument(
        "--country",
        required=True,
        help='Country name, e.g. "France", "United States"',
    )
    parser.add_argument(
        "--max-pages",
        type=int,
        default=15,
        help="Maximum number of search-result pages to scrape (default: 15)",
    )
    parser.add_argument(
        "--headed",
        action="store_true",
        help="Run the browser visibly (useful for debugging)",
    )

    args = parser.parse_args()

    scraper = AirbnbScraper(
        city=args.city,
        country=args.country,
        max_pages=args.max_pages,
        headless=not args.headed,
    )

    listings = asyncio.run(scraper.run())

    if listings:
        filepath = export_to_excel(listings, args.city, args.country)
        print(f"\n{'=' * 60}")
        print(f"  Done!  {len(listings)} listings exported to:  {filepath}")
        print(f"{'=' * 60}\n")
    else:
        print("\nNo listings were found. Check your --city / --country values and try again.\n")


if __name__ == "__main__":
    main()
