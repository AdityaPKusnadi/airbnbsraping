# Airbnb Listing Scraper

Scrapes Airbnb listings for **any city and country** and exports results to an
Excel file (`.xlsx`) with the following columns:

| Column | Description |
|---|---|
| URL | Full Airbnb listing URL |
| Title | Listing headline |
| Price per Night | Displayed nightly rate (currency included) |
| Airbnb Service Fee | Service fee shown in the price breakdown |
| Ratings | Overall star rating |
| Number of Reviews | Total review count |
| Reviews | Review text + nights stayed (delimited by `\|\|\|`) |
| Description | Full listing description |
| Address | Location / address shown on the listing |

---

## Quick start

```bash
# 1. Install Python dependencies
pip install -r requirements.txt

# 2. Install the Playwright Chromium browser (one-time)
playwright install chromium

# 3. Run the scraper for any city / country
python airbnb_scraper.py --city "Paris" --country "France"
```

The script will create an Excel file in the current directory, e.g.
`airbnb_Paris_France_20260309_153012.xlsx`.

---

## Changing the target location

Simply pass different `--city` and `--country` arguments:

```bash
# London, UK
python airbnb_scraper.py --city "London" --country "United Kingdom"

# New York, USA
python airbnb_scraper.py --city "New York" --country "United States"

# Tokyo, Japan
python airbnb_scraper.py --city "Tokyo" --country "Japan"

# A specific neighbourhood
python airbnb_scraper.py --city "Marrakech Medina" --country "Morocco"
```

---

## All CLI options

| Flag | Default | Description |
|---|---|---|
| `--city` | *(required)* | City or neighbourhood name |
| `--country` | *(required)* | Country name |
| `--max-pages` | `15` | Maximum search-result pages to scrape |
| `--headed` | off | Show the browser window (useful for debugging) |

---

## Project files

| File | Purpose |
|---|---|
| `airbnb_scraper.py` | Main scraper script |
| `requirements.txt` | Python dependencies |
| `README.md` | This file |

---

## Notes

* The scraper uses **Playwright** (headless Chromium) to render Airbnb's
  JavaScript-heavy pages.
* Data is extracted first from the **embedded JSON** in the page source
  (most reliable), then from **DOM selectors** as a fallback.
* A 2-second delay is added between listing page visits to be respectful to the
  server.
* Duplicate listings are automatically removed (by URL).
* If Airbnb changes its page structure, the CSS selectors in
  `_fill_from_dom()` may need updating — the JSON extraction path is more
  resilient.
