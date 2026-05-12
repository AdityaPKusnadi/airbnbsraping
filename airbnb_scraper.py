"""
Airbnb Listing Scraper
======================
Scrapes Airbnb listings for any city / country and exports to Excel (.xlsx).

Approach
--------
1. Navigate Airbnb search results using Playwright (headless Chromium).
2. Extract listing data from search-result card containers (title, price, ratings).
3. Visit each listing page (with date params from search) for detailed data:
   description, address, reviews, and service fee.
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
ITEMS_PER_PAGE = 18  # Airbnb shows ~18 results per page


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
        for sel in [
            'button[data-testid="accept-btn"]',
            'button:has-text("OK")',
            'button:has-text("Got it")',
            'button:has-text("Accept")',
            'button:has-text("Close")',
            'button[aria-label="Close"]',
        ]:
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

    # =====================================================================
    # PHASE 1 — Search results: extract cards with URL, title, price, rating
    # =====================================================================

    async def _collect_listings_from_search(self, context) -> list[dict]:
        """Paginate through search results and extract listing data from cards."""
        all_listings: list[dict] = []
        page = await context.new_page()

        for pg in range(1, self.max_pages + 1):
            url = self._search_url(pg)
            log.info(f"Search page {pg}: {url}")

            try:
                await page.goto(url, wait_until="networkidle", timeout=90_000)
            except Exception:
                try:
                    await page.goto(url, wait_until="domcontentloaded", timeout=60_000)
                    await page.wait_for_timeout(8000)
                except Exception as e:
                    log.warning(f"Could not load search page {pg}: {e}")
                    break

            if pg == 1:
                await self._dismiss_popups(page)

            await self._scroll_page(page, scrolls=6)

            # --- Extract listing cards from the DOM ---
            new_count = 0
            cards = await page.query_selector_all('div[data-testid="card-container"]')

            for card in cards:
                listing = await self._parse_card(card)
                if listing and listing["url"]:
                    lid = self._listing_id_from_url(listing["url"])
                    if lid and lid not in self.seen_ids:
                        self.seen_ids.add(lid)
                        all_listings.append(listing)
                        new_count += 1

            log.info(f"  Found {new_count} new listings  (total: {len(all_listings)})")

            if new_count == 0:
                log.info("  No new listings — stopping pagination.")
                break

            # Check for Next page
            next_btn = await page.query_selector('a[aria-label="Next"]')
            if not next_btn:
                log.info("  No 'Next' button — last page reached.")
                break

        await page.close()
        return all_listings

    async def _parse_card(self, card) -> dict | None:
        """Parse a single listing card to extract URL, title, price, ratings."""
        data = {
            "url": "",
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
            # --- URL: first /rooms/ link inside the card (keeps date params) ---
            link = await card.query_selector('a[href*="/rooms/"]')
            if not link:
                return None
            href = await link.get_attribute("href")
            if not href:
                return None
            data["url"] = urljoin(BASE_URL, href)

            # --- Parse the card's visible text ---
            card_text = (await card.inner_text()).strip()
            lines = [ln.strip() for ln in card_text.split("\n") if ln.strip()]

            # Title: line after "Apartment/Room/... in <City>"
            # Airbnb cards show  "Apartment in Paris" then the listing title
            PROPERTY_TYPES = (
                r"Apartment|Room|Home|Condo|Rental unit|Loft|Cabin|Villa|"
                r"Treehouse|Tiny home|Guest suite|Place to stay|Townhouse|"
                r"Cottage|Castle|Bungalow|Chalet|Boat|Houseboat|Tent|"
                r"Campervan|Farm stay|Resort|Hostel|Hotel"
            )
            for i, line in enumerate(lines):
                if re.match(rf"({PROPERTY_TYPES})\s+in\s+", line, re.I):
                    if i + 1 < len(lines):
                        data["title"] = lines[i + 1]
                    break

            # Fallback: use the aria-label on the card group
            if not data["title"]:
                group = await card.query_selector('[role="group"]')
                if group:
                    aria = await group.get_attribute("aria-label") or ""
                    if aria:
                        data["title"] = aria

            # Price: first line matching a currency pattern
            # Handles $, €, £, ¥, ₹ symbols AND letter codes like Rp, kr, R, etc.
            CURRENCY_RE = r"(?:[\$\€\£\¥\₹]|[A-Za-z]{1,3})\s*[\d][\d,.]+"
            for line in lines:
                m = re.match(rf"^({CURRENCY_RE})", line)
                if m:
                    data["price_per_night"] = m.group(1)
                    idx = lines.index(line)
                    if idx + 1 < len(lines):
                        nxt = lines[idx + 1].lower()
                        if "night" in nxt:
                            data["price_per_night"] += f" {lines[idx + 1]}"
                    break

            # Rating + review count: "5.0 (11)" or "4.93 (28)"
            for line in lines:
                m = re.match(r"(\d+\.?\d*)\s*\((\d+)\)", line)
                if m:
                    data["ratings"] = m.group(1)
                    data["num_reviews"] = m.group(2)
                    break
                # Extended: "5.0 out of 5 average rating, 11 reviews"
                m2 = re.search(
                    r"(\d+\.?\d*)\s*out of 5.*?(\d+)\s*review",
                    line,
                    re.I,
                )
                if m2:
                    data["ratings"] = m2.group(1)
                    data["num_reviews"] = m2.group(2)
                    break

        except Exception as e:
            log.debug(f"Card parse error: {e}")
            return None

        return data

    # =====================================================================
    # PHASE 2 — Individual listing pages: description, address, reviews, fee
    # =====================================================================

    async def _scrape_listing_detail(self, context, listing: dict):
        """Visit a listing page and fill in description, address, reviews, fee.
        Also verify/improve title and extract price if missing."""
        page = await context.new_page()

        try:
            await page.goto(
                listing["url"],
                wait_until="domcontentloaded",
                timeout=45_000,
            )
            await page.wait_for_timeout(4000)
            await self._dismiss_popups(page)
            await self._scroll_page(page, scrolls=3)

            # --- Title: always prefer page title (most reliable source) ---
            page_title = await page.title()
            if page_title:
                # Format: "Title - Apartments for Rent in City - Airbnb"
                clean_title = page_title.split(" - ")[0].strip()
                if clean_title and len(clean_title) > 3:
                    listing["title"] = clean_title

            # Fallback: first h1 on the page
            if not listing["title"]:
                h1 = await page.query_selector("h1")
                if h1:
                    listing["title"] = (await h1.inner_text()).strip()

            # --- Price: always try to get from sidebar (more detailed) ---
            sidebar_price = await self._extract_price_from_sidebar(page)
            if sidebar_price:
                listing["price_per_night"] = sidebar_price

            # --- Service fee ---
            listing["airbnb_service_fee"] = await self._extract_service_fee(page)

            # --- Rating / review count from detail page (if missing) ---
            if not listing["ratings"]:
                listing["ratings"] = await self._extract_rating_from_page(page)
            if not listing["num_reviews"]:
                listing["num_reviews"] = await self._extract_review_count_from_page(page)

            # --- Description ---
            listing["description"] = await self._extract_description(page)

            # --- Address ---
            listing["address"] = await self._extract_address(page)

            # --- Reviews ---
            listing["reviews"] = await self._extract_reviews(page)

            log.info(f"  OK  {listing['title'][:70]}")

        except Exception as e:
            log.error(f"  FAIL  {listing['url']}: {e}")
        finally:
            await page.close()

    # ----- Detail extractors -----------------------------------------------

    async def _safe_text(self, page_or_el, selector: str, default: str = "") -> str:
        """Safely get inner text of the first match for *selector*."""
        try:
            el = await page_or_el.query_selector(selector)
            if el:
                return (await el.inner_text()).strip()
        except Exception:
            pass
        return default

    async def _extract_price_from_sidebar(self, page) -> str:
        """Extract the nightly price from the booking sidebar."""
        # Universal currency regex: handles $, €, £, Rp, kr, R, etc.
        CUR = r"(?:[\$\€\£\¥\₹]|[A-Za-z]{1,3})\s*[\d][\d,.]+"

        sidebar_text = await self._safe_text(
            page, '[data-section-id="BOOK_IT_SIDEBAR"]'
        )
        if not sidebar_text:
            return ""

        # Try clicking "Show price" / "Show price breakdown" for details
        try:
            btns = await page.query_selector_all(
                '[data-section-id="BOOK_IT_SIDEBAR"] button'
            )
            for btn in btns:
                text = (await btn.inner_text()).strip().lower()
                if "show price" in text or "price detail" in text or "price break" in text:
                    await btn.click()
                    await page.wait_for_timeout(2000)
                    # Re-read sidebar after expanding
                    sidebar_text = await self._safe_text(
                        page, '[data-section-id="BOOK_IT_SIDEBAR"]'
                    )
                    break
        except Exception:
            pass

        # 1. "X per night" pattern
        m = re.search(rf"({CUR})\s*(per\s*night|/\s*night)", sidebar_text, re.I)
        if m:
            return f"{m.group(1)} per night"

        # 2. "X x N nights" pattern (nightly rate in breakdown)
        m = re.search(rf"({CUR})\s*x\s*\d+\s*nights?", sidebar_text, re.I)
        if m:
            return f"{m.group(1)} per night"

        # 3. Any currency amount in the sidebar (total price)
        m = re.search(rf"({CUR})", sidebar_text)
        if m:
            return m.group(1)

        return ""

    async def _extract_service_fee(self, page) -> str:
        """Extract the Airbnb service fee from the price breakdown."""
        CUR = r"(?:[\$\€\£\¥\₹]|[A-Za-z]{1,3})\s*[\d][\d,.]+"
        try:
            sidebar_text = await self._safe_text(
                page, '[data-section-id="BOOK_IT_SIDEBAR"]'
            )
            if sidebar_text and "service fee" in sidebar_text.lower():
                # "Airbnb service fee $42"  or  "$42 service fee"
                m = re.search(
                    rf"service\s*fee\s*[:\s]*({CUR})",
                    sidebar_text,
                    re.I,
                )
                if m:
                    return m.group(1)
                m = re.search(
                    rf"({CUR})\s*.*?service\s*fee",
                    sidebar_text,
                    re.I,
                )
                if m:
                    return m.group(1)

            # Try "Show price breakdown" button
            btns = await page.query_selector_all("button")
            for btn in btns:
                text = (await btn.inner_text()).strip().lower()
                if "price" in text and ("break" in text or "detail" in text or "show" in text):
                    await btn.click()
                    await page.wait_for_timeout(2000)
                    body_text = await self._safe_text(page, "body")
                    m = re.search(
                        rf"service\s*fee\s*[:\s]*({CUR})",
                        body_text,
                        re.I,
                    )
                    if m:
                        return m.group(1)
                    m = re.search(
                        rf"({CUR})\s*.*?service\s*fee",
                        body_text,
                        re.I,
                    )
                    if m:
                        return m.group(1)
                    break
        except Exception:
            pass
        return ""

    async def _extract_rating_from_page(self, page) -> str:
        """Extract overall rating from the listing page."""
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
        # Fallback: JSON
        json_data = await self._extract_page_json(page)
        if json_data:
            for key in ("guestSatisfactionOverall", "ratingValue", "avgRating"):
                vals = self._find_in_json(json_data, key)
                for v in vals:
                    if v and str(v).replace(".", "", 1).isdigit():
                        return str(v)
        return ""

    async def _extract_review_count_from_page(self, page) -> str:
        """Extract review count from the listing page."""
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

    async def _extract_description(self, page) -> str:
        """Extract the listing description, clicking 'Show more' if needed."""
        # Click "Show more" inside description section
        try:
            section = await page.query_selector(
                '[data-section-id="DESCRIPTION_DEFAULT"]'
            )
            if section:
                btn = await section.query_selector("button")
                if btn:
                    btn_text = (await btn.inner_text()).strip().lower()
                    if "show more" in btn_text or "read more" in btn_text:
                        await btn.click()
                        await page.wait_for_timeout(1500)
        except Exception:
            pass

        # Read description text
        for sel in [
            '[data-section-id="DESCRIPTION_DEFAULT"]',
            '[data-section-id="DESCRIPTION"]',
        ]:
            text = await self._safe_text(page, sel)
            if text and len(text) > 30:
                text = re.sub(r"Show (more|less)\s*$", "", text, flags=re.I).strip()
                return text

        # Fallback: JSON
        json_data = await self._extract_page_json(page)
        if json_data:
            for key in ("htmlDescription", "description"):
                descs = self._find_in_json(json_data, key)
                for d in descs:
                    if isinstance(d, dict):
                        d = d.get("htmlText", "") or d.get("value", "")
                    if isinstance(d, str) and len(d) > 30:
                        clean = re.sub(r"<[^>]+>", " ", d)
                        clean = re.sub(r"\s+", " ", clean).strip()
                        return clean
        return ""

    async def _extract_address(self, page) -> str:
        """Extract the listing address from the LOCATION section."""
        # The LOCATION_DEFAULT section shows:
        # "Where you'll be\nParis, Île-de-France, France\n..."
        loc_text = await self._safe_text(
            page, '[data-section-id="LOCATION_DEFAULT"]'
        )
        if loc_text:
            lines = [ln.strip() for ln in loc_text.split("\n") if ln.strip()]
            for line in lines:
                if line.lower() in ("where you'll be", "show more", "show less"):
                    continue
                if "exact location" in line.lower():
                    continue
                if len(line) > 3 and "," in line:
                    return line
                if len(line) > 5:
                    return line

        # Fallback: JSON
        json_data = await self._extract_page_json(page)
        if json_data:
            for key in ("locationTitle", "city"):
                vals = self._find_in_json(json_data, key)
                for v in vals:
                    if isinstance(v, str) and len(v) > 3:
                        return v

        return f"{self.city}, {self.country}"

    async def _extract_reviews(self, page) -> str:
        """Open the reviews modal, scroll, and extract review text + nights."""
        reviews: list[str] = []
        try:
            # Click "Show all … reviews" button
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
                return await self._extract_reviews_inline(page)

            # Modal should now be open
            modal = await page.query_selector('[role="dialog"]')
            container = modal if modal else page

            # Scroll inside modal to load more reviews
            if modal:
                for _ in range(8):
                    try:
                        await modal.evaluate("el => el.scrollBy(0, 1000)")
                    except Exception:
                        try:
                            await page.evaluate(
                                "(el) => el.scrollBy(0, 1000)", modal
                            )
                        except Exception:
                            pass
                    await page.wait_for_timeout(800)

            # Extract review blocks
            review_els = await container.query_selector_all(
                '[data-review-id], [role="listitem"]'
            )
            if not review_els:
                review_els = await container.query_selector_all(
                    'div[class*="review"], li[class*="review"]'
                )

            for rev_el in review_els[:30]:
                review_text = ""
                nights_stayed = ""

                # Review body = longest <span> inside this block
                try:
                    spans = await rev_el.query_selector_all("span")
                    longest = ""
                    for span in spans:
                        t = (await span.inner_text()).strip()
                        if len(t) > len(longest):
                            longest = t
                    if len(longest) > 15:
                        review_text = longest
                except Exception:
                    pass

                # Nights stayed info
                try:
                    full = (await rev_el.inner_text()).strip()
                    m = re.search(
                        r"stayed?\s+(?:a\s+few\s+)?(\d+)?\s*nights?",
                        full,
                        re.I,
                    )
                    if m:
                        nights_stayed = (
                            f"{m.group(1)} night(s)" if m.group(1) else "a few nights"
                        )
                    elif "stayed a few nights" in full.lower():
                        nights_stayed = "a few nights"
                except Exception:
                    pass

                if review_text:
                    entry = review_text
                    if nights_stayed:
                        entry += f" [{nights_stayed}]"
                    reviews.append(entry)

            # Close modal
            try:
                close_btn = await page.query_selector(
                    'button[aria-label="Close"], '
                    '[role="dialog"] button:first-child'
                )
                if close_btn:
                    await close_btn.click()
            except Exception:
                pass

        except Exception as e:
            log.debug(f"Review extraction error: {e}")

        return " ||| ".join(reviews)

    async def _extract_reviews_inline(self, page) -> str:
        """Fallback: extract whatever reviews are visible on the page itself."""
        reviews = []
        try:
            section = await page.query_selector(
                '[data-section-id="REVIEWS_DEFAULT"]'
            )
            if not section:
                return ""
            rev_els = await section.query_selector_all('[role="listitem"]')
            for rev_el in rev_els[:20]:
                full = (await rev_el.inner_text()).strip()
                parts = [p.strip() for p in full.split("\n") if p.strip()]
                longest = max(parts, key=len) if parts else ""
                if len(longest) > 15:
                    nights = ""
                    m = re.search(
                        r"stayed?\s+(?:a\s+few\s+)?(\d+)?\s*nights?",
                        full,
                        re.I,
                    )
                    if m:
                        nights = f"{m.group(1) or 'a few'} night(s)"
                    entry = longest
                    if nights:
                        entry += f" [{nights}]"
                    reviews.append(entry)
        except Exception:
            pass
        return " ||| ".join(reviews)

    # ----- Main entry point ------------------------------------------------

    async def run(self) -> list[dict]:
        """Execute the full scrape pipeline and return collected listings."""
        log.info(f"Target: {self.city}, {self.country}")
        log.info(f"Max search pages: {self.max_pages}  |  Headless: {self.headless}")

        async with async_playwright() as pw:
            browser, context = await self._launch_browser(pw)

            try:
                # ---- Phase 1: extract listings from search result cards ----
                log.info("=" * 60)
                log.info("PHASE 1  —  Collecting listings from search result cards")
                log.info("=" * 60)
                self.listings = await self._collect_listings_from_search(context)
                log.info(f"Total unique listings found: {len(self.listings)}")

                if not self.listings:
                    log.warning(
                        "No listings found. Double-check the city/country spelling "
                        "and make sure Airbnb has listings there."
                    )
                    return []

                # ---- Phase 2: enrich each listing with detail page data ----
                log.info("=" * 60)
                log.info("PHASE 2  —  Scraping individual listing pages for details")
                log.info("=" * 60)
                for idx, listing in enumerate(self.listings, 1):
                    log.info(f"[{idx}/{len(self.listings)}]  {listing['url'][:80]}")
                    await self._scrape_listing_detail(context, listing)
                    await asyncio.sleep(2)  # polite delay

            finally:
                await browser.close()

        # De-duplicate by URL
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
    header_fill = PatternFill(
        start_color="FF5A5F", end_color="FF5A5F", fill_type="solid"
    )

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )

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
        print(
            "\nNo listings were found. Check your --city / --country values "
            "and try again.\n"
        )


if __name__ == "__main__":
    main()
