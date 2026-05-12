"""Diagnose search results page structure."""
import asyncio, json, re
from playwright.async_api import async_playwright
from urllib.parse import quote

SEARCH_URL = f"https://www.airbnb.com/s/{quote('Paris, France')}/homes"

def find_key(data, key, results=None):
    if results is None:
        results = []
    if isinstance(data, dict):
        for k, v in data.items():
            if k == key:
                results.append(v)
            find_key(v, key, results)
    elif isinstance(data, list):
        for item in data:
            find_key(item, key, results)
    return results


async def diagnose_search():
    async with async_playwright() as pw:
        browser = await pw.chromium.launch(
            headless=True,
            args=["--disable-blink-features=AutomationControlled", "--no-sandbox"],
        )
        ctx = await browser.new_context(
            viewport={"width": 1920, "height": 1080},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
            locale="en-US",
        )
        await ctx.add_init_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
        )
        page = await ctx.new_page()
        print(f"Loading: {SEARCH_URL}")
        try:
            await page.goto(SEARCH_URL, wait_until="networkidle", timeout=60000)
        except Exception:
            await page.goto(SEARCH_URL, wait_until="domcontentloaded", timeout=60000)
        await page.wait_for_timeout(8000)

        # Scroll
        for _ in range(3):
            await page.evaluate("window.scrollBy(0, window.innerHeight)")
            await page.wait_for_timeout(1000)

        # 1. Listing card structure - find a card with /rooms/ link
        print("=== LISTING CARDS ===")
        cards = await page.query_selector_all('div[data-testid="card-container"], div[itemprop="itemListElement"]')
        print(f"  Found {len(cards)} card containers")

        # Try to find listing items by link
        links = await page.query_selector_all('a[href*="/rooms/"]')
        print(f"  Found {len(links)} /rooms/ links")

        # Get the parent container of first few links and extract text
        for i, link in enumerate(links[:3]):
            print(f"\n  --- Link {i+1} ---")
            href = await link.get_attribute("href")
            link_text = (await link.inner_text()).strip()
            print(f"  href: {href[:100]}")
            print(f"  link inner text ({len(link_text)} chars): {link_text[:300]}")

            # Get parent's text
            parent = await link.evaluate_handle("el => el.closest('[role=\"group\"]') || el.parentElement.parentElement.parentElement")
            if parent:
                parent_text = await parent.evaluate("el => el.innerText")
                print(f"  parent text ({len(parent_text)} chars): {parent_text[:400]}")

        # 2. JSON structure for search results
        print("\n=== SEARCH JSON KEYS ===")
        for script_id in ["data-deferred-state-0", "data-deferred-state", "data-state"]:
            el = await page.query_selector(f"script#{script_id}")
            if el:
                raw = await el.inner_text()
                data = json.loads(raw)
                for key in [
                    "listingTitle", "name", "listingName",
                    "priceString", "structuredDisplayPrice", "formattedPrice",
                    "price", "originalPrice", "discountedPrice",
                    "avgRatingLocalized", "avgRating", "reviewsCount",
                    "qualifiedPrice", "secondaryLine",
                    "listingId", "id",
                    "accessibilityLabel",
                    "priceDisplayQualifier",
                ]:
                    vals = find_key(data, key)
                    if vals:
                        shown = [str(v)[:200] for v in vals[:3]]
                        print(f"  {key}: {shown}  (total: {len(vals)})")

                # Also look for the specific search results array
                for key in ["searchResults", "sections", "items", "listing"]:
                    vals = find_key(data, key)
                    if vals:
                        print(f"  {key}: [found {len(vals)} values, first type: {type(vals[0]).__name__}]")
                break

        # 3. Price display in DOM
        print("\n=== PRICE-LIKE TEXT IN DOM ===")
        spans = await page.query_selector_all("span")
        count = 0
        for span in spans:
            t = (await span.inner_text()).strip()
            if t and ("per night" in t.lower() or "night" in t.lower()) and len(t) < 60:
                print(f"  {t}")
                count += 1
                if count >= 10:
                    break

        # Also check for $ sign
        print("\n=== CURRENCY SPANS ===")
        count = 0
        for span in spans:
            t = (await span.inner_text()).strip()
            if t and re.match(r"^[\$\€\£]", t) and len(t) < 30:
                print(f"  {t}")
                count += 1
                if count >= 15:
                    break

        await browser.close()

asyncio.run(diagnose_search())
