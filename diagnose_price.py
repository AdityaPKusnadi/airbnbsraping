"""Quick test: does adding dates to the URL show prices?"""
import asyncio, json, re
from playwright.async_api import async_playwright

# Add check-in/check-out dates to force price display
LISTING_URL = "https://www.airbnb.com/rooms/1258469252312127956?check_in=2026-04-01&check_out=2026-04-03&adults=2"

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


async def test_prices():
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

        # Scroll to load everything
        for _ in range(3):
            await page.evaluate("window.scrollBy(0, window.innerHeight)")
            await page.wait_for_timeout(1000)

        # Check booking sidebar
        print("=== BOOKING SIDEBAR TEXT ===")
        el = await page.query_selector('[data-section-id="BOOK_IT_SIDEBAR"]')
        if el:
            t = await el.inner_text()
            print(t[:800])

        # Check price spans
        print("\n=== PRICE-LIKE SPANS ===")
        spans = await page.query_selector_all("span")
        for span in spans:
            t = (await span.inner_text()).strip()
            if t and re.match(r"^[\$\€\£\¥\₹][\d,]+", t):
                print(f"  {t}")
            elif t and "per night" in t.lower():
                print(f"  [per night]: {t}")
            elif t and "service fee" in t.lower():
                print(f"  [service fee]: {t}")

        # Check JSON for price
        print("\n=== JSON PRICE KEYS ===")
        for script_id in ["data-deferred-state-0", "data-deferred-state", "data-state"]:
            el2 = await page.query_selector(f"script#{script_id}")
            if el2:
                raw = await el2.inner_text()
                data = json.loads(raw)
                for key in ["priceString", "structuredDisplayPrice", "formattedPrice",
                             "price", "originalPrice", "discountedPrice", "total",
                             "priceItems", "amount", "amountFormatted", "priceBreakdown",
                             "secondaryLine", "priceDisplayQualifier"]:
                    vals = find_key(data, key)
                    if vals:
                        shown = [str(v)[:150] for v in vals[:5]]
                        print(f"  {key}: {shown}")
                break

        # Location section
        print("\n=== LOCATION SECTION ===")
        loc = await page.query_selector('[data-section-id="LOCATION_DEFAULT"]')
        if loc:
            t = await loc.inner_text()
            print(t[:500])

        await browser.close()


asyncio.run(test_prices())
