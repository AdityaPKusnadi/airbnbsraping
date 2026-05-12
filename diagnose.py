"""Diagnostic script to inspect Airbnb listing page structure."""
import asyncio, json, re
from playwright.async_api import async_playwright

LISTING_URL = "https://www.airbnb.com/rooms/1258469252312127956"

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


async def diagnose():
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
        await page.goto(LISTING_URL, wait_until="domcontentloaded", timeout=45000)
        await page.wait_for_timeout(5000)

        # 1. Page title
        print("=== PAGE TITLE ===")
        print(await page.title())

        # 2. All h1
        print("\n=== H1 ELEMENTS ===")
        h1s = await page.query_selector_all("h1")
        for h1 in h1s:
            print(f"  h1: {(await h1.inner_text()).strip()[:150]}")

        # 3. Meta og:title
        print("\n=== META OG:TITLE ===")
        og = await page.query_selector('meta[property="og:title"]')
        if og:
            print(f"  {await og.get_attribute('content')}")

        # 4. Spans with currency
        print("\n=== PRICE-LIKE SPANS (first 10) ===")
        spans = await page.query_selector_all("span")
        price_count = 0
        for span in spans:
            t = (await span.inner_text()).strip()
            if t and re.match(r"^[\$\€\£\¥][\d,]+", t):
                print(f"  {t}")
                price_count += 1
                if price_count >= 10:
                    break

        # 5. JSON data
        print("\n=== JSON DATA KEYS ===")
        for script_id in ["data-deferred-state-0", "data-deferred-state", "data-state"]:
            el = await page.query_selector(f"script#{script_id}")
            if el:
                raw = await el.inner_text()
                data = json.loads(raw)
                for search_key in [
                    "listingTitle", "name", "priceString", "structuredDisplayPrice",
                    "formattedPrice", "price", "originalPrice", "discountedPrice",
                    "total", "ratingValue", "avgRating", "guestSatisfactionOverall",
                    "reviewCount", "visibleReviewCount", "locationTitle", "city",
                    "neighborhood", "sectionComponentType",
                ]:
                    vals = find_key(data, search_key)
                    if vals:
                        shown = [str(v)[:120] for v in vals[:5]]
                        print(f"  {search_key}: {shown}  (total: {len(vals)})")
                break

        # 6. data-section-id
        print("\n=== DATA-SECTION-ID ===")
        sections = await page.query_selector_all("[data-section-id]")
        for sec in sections:
            sid = await sec.get_attribute("data-section-id")
            print(f"  section: {sid}")

        # 7. Booking sidebar text
        print("\n=== BOOKING SIDEBAR TEXT ===")
        for sel in [
            '[data-section-id="BOOK_IT_SIDEBAR"]',
            '[data-plugin-in-point-id="BOOK_IT_SIDEBAR"]',
        ]:
            el = await page.query_selector(sel)
            if el:
                t = await el.inner_text()
                print(f"  ({sel}): {t[:600]}")
                break

        # 8. all divs/spans mentioning "night" 
        print("\n=== ELEMENTS WITH 'night' (first 10) ===")
        all_els = await page.query_selector_all("span, div")
        night_count = 0
        for el in all_els:
            t = (await el.inner_text()).strip()
            if t and "night" in t.lower() and len(t) < 80:
                print(f"  {t}")
                night_count += 1
                if night_count >= 10:
                    break

        await browser.close()


asyncio.run(diagnose())
