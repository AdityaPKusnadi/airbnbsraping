"""Diagnose listing page with date params from actual search results."""
import asyncio, json, re
from playwright.async_api import async_playwright

# URL with date params from actual search results
LISTING_URL = (
    "https://www.airbnb.com/rooms/1258469252312127956"
    "?search_mode=regular_search&adults=1&check_in=2026-07-06&check_out=2026-07-11"
)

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
        print(f"Loading: {LISTING_URL}")
        await page.goto(LISTING_URL, wait_until="domcontentloaded", timeout=45000)
        await page.wait_for_timeout(5000)

        for _ in range(3):
            await page.evaluate("window.scrollBy(0, window.innerHeight)")
            await page.wait_for_timeout(1000)

        # 1. Page title
        print("\n=== PAGE TITLE ===")
        pt = await page.title()
        print(f"  Raw: {pt}")
        print(f"  Split: {pt.split(' - ')[0].strip()}")

        # 2. First h1
        print("\n=== FIRST H1 ===")
        h1 = await page.query_selector("h1")
        if h1:
            print(f"  {(await h1.inner_text()).strip()}")

        # 3. Booking sidebar
        print("\n=== BOOKING SIDEBAR ===")
        sidebar = await page.query_selector('[data-section-id="BOOK_IT_SIDEBAR"]')
        if sidebar:
            t = (await sidebar.inner_text()).strip()
            print(t[:600])
        else:
            print("  NOT FOUND")

        # 4. JSON price keys
        print("\n=== JSON PRICE DATA ===")
        for script_id in ["data-deferred-state-0", "data-deferred-state", "data-state"]:
            el = await page.query_selector(f"script#{script_id}")
            if el:
                raw = await el.inner_text()
                data = json.loads(raw)
                for key in [
                    "priceString", "structuredDisplayPrice", "formattedPrice",
                    "price", "originalPrice", "discountedPrice", "total",
                    "amount", "amountFormatted", "priceBreakdown",
                    "listingTitle", "name",
                ]:
                    vals = find_key(data, key)
                    if vals:
                        shown = [str(v)[:180] for v in vals[:3]]
                        print(f"  {key}: {shown}")
                break

        # 5. Location section
        print("\n=== LOCATION SECTION ===")
        loc = await page.query_selector('[data-section-id="LOCATION_DEFAULT"]')
        if loc:
            t = (await loc.inner_text()).strip()
            print(t[:400])

        # 6. Any text containing currency or "per night"
        print("\n=== ALL TEXT WITH 'per night' OR '$' ===")
        all_spans = await page.query_selector_all("span, div")
        count = 0
        for el in all_spans:
            t = (await el.inner_text()).strip()
            if t and len(t) < 60 and ("per night" in t.lower() or (re.match(r"[\$€£¥₹]", t) and any(c.isdigit() for c in t))):
                print(f"  {t}")
                count += 1
                if count >= 10:
                    break

        await browser.close()

asyncio.run(diagnose())
