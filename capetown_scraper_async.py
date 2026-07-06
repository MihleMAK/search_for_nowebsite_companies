"""
Cape Town Business Scraper — ASYNC VERSION
Runs multiple searches concurrently for much faster results.
Includes:
  - Google Search verification (catches businesses with websites not listed on Maps)
  - Business description from Google Search
"""

import asyncio
import csv
import random
import time
import urllib.parse
from datetime import datetime
from collections import defaultdict
from playwright.async_api import async_playwright, Browser
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# CONFIG — edit these before running 

CATEGORIES = [
    # Beauty & Personal Care
    "spa salons",
    "beauty salons",
    "hair salons",
    "nail salons",
    "barbershops",
    "tattoo studios",
    "eyelash extensions",
    "makeup artists",
    "eyebrow threading",

    # Trades
    "plumbers",
    "electricians",
    "roofers",
    "painters & decorators",
    "tilers & flooring",
    "carpenters & joiners",
    "glaziers",
    "waterproofing services",
    "air conditioning & HVAC",
    "contractors",

    # Automotive
    "panel beaters",
    "auto mechanics & repairs",
    "tyre shops",
    "car rentals",
    "auto electricians",
    "car audio & accessories",
    "car wash & detailing",

    # Food & Beverage
    "restaurants & cafes",
    "takeaways & fast food",
    "butcheries",
    "bakeries",
    "food trucks",
    "shisa nyama",
    "taverns & shebeens",
    "catering services",
    "catering equipment hire",

    # Health & Wellness
    "healthcare",
    "physiotherapy & chiropractors",
    "dentists",
    "optometrists",
    "dietitians & nutritionists",
    "gyms & fitness studios",
    "personal trainers",
    "massage therapists",
    "traditional healers",

    # Home & Garden
    "landscaping & gardening",
    "pool cleaning & maintenance",
    "irrigation services",
    "interior designers",
    "furniture repairs",
    "upholstery",
    "cleaning services",
    "pest control",

    # Professional Services
    "legal services",
    "financial services",
    "accountants & bookkeepers",
    "tax consultants",
    "real estate & property",
    "immigration consultants",
    "life coaches",
    "IT services",

    # Education & Training
    "tutors",
    "driving schools",
    "creche & daycare",
    "tutoring centres",
    "music lessons",
    "art classes",
    "language schools",

    # Creative & Media
    "photographers",
    "videographers",
    "graphic designers",
    "DJs & entertainment",
    "printing & signage",
    "sound & AV equipment hire",
    "event planning",

    # Logistics & Transport
    "moving services",
    "courier & delivery services",
    "freight & trucking",
    "chauffeur services",

    # Retail (local/niche)
    "fashion & clothing retail",
    "supermarkets & grocery",
    "hardware & building supplies",
    "pet shops & grooming",
    "electronics repair",
    "cellphone repairs",
    "shoe repairs & cobblers",
    "tailors & alterations",
    "second-hand & thrift stores",
]

SUBURBS = [
    "Cape Town CBD",
    "Woodstock",
    "Observatory",
    "Bellville",
    "Parow",
    "Mitchells Plain",
    "Khayelitsha",
    "Wynberg",
    "Claremont",
    "Paarl",
    "Stellenbosch",
    "Somerset West",
    "Durbanville",
    "Tyger Valley",
    "Brackenfell",
    "Kuils River",
    "Parklands",
    "Table View",
    "Milnerton",
    "Goodwood",
    "Rondebosch",
]

MAX_RESULTS_PER_SEARCH = 20
N_WORKERS              = 5
OUTPUT_FILE            = "capetown_no_website_v5.xlsx"
CSV_FILE               = "capetown_no_website_v5.csv"

# Domains that are NOT real business websites
SOCIAL_DOMAINS = {
    # Social media
    "facebook.com", "instagram.com", "tiktok.com",
    "twitter.com", "x.com", "youtube.com", "linkedin.com",
    "wa.me", "linktr.ee", "snapchat.com", "pinterest.com",
    # Google
    "google.com", "maps.google.com", "googleapis.com",
    # Booking & appointment platforms
    "fresha.com", "heygoldie.com", "booksy.com", "zapper.com",
    "treatwell.com", "vagaro.com", "timely.com", "mindbody.io",
    "square.com", "squareup.com", "appointy.com", "setmore.com",
    "reservio.com", "bookedin.com", "schedulicity.com",
    # Directories & review sites
    "yelp.com", "tripadvisor.com", "yellowpages.com",
    "yellosa.co.za", "brabys.com", "cylex.co.za",
    "trustedtraders.co.za", "snupit.co.za", "bidorbuy.co.za",
    "gumtree.co.za", "olx.co.za", "privateproperty.co.za",
    "property24.com", "takealot.com", "pricehunt.co.za",
    # Generic platforms
    "wix.com", "wordpress.com", "blogspot.com", "weebly.com",
}


# Shared state 
all_leads: list = []
leads_lock      = asyncio.Lock()
csv_lock        = asyncio.Lock()
progress_lock   = asyncio.Lock()
completed       = 0
total_jobs      = 0



NAME_SELECTORS = [
    "h1.DUwDvf",
    "h1.fontHeadlineLarge",
    "h1",
    '[aria-label][role="main"] h1',
    'div[data-attrid="title"] span',
]


def is_real_website(url: str) -> bool:
    """Returns True if a URL is a real business website (not social/Google)."""
    if not url:
        return False
    try:
        domain = urllib.parse.urlparse(url).netloc.lower().lstrip("www.")
        return not any(s in domain for s in SOCIAL_DOMAINS)
    except Exception:
        return False


async def google_search_business(page, name: str, suburb: str) -> dict:
    """
    Search Google for the business name.
    Checks if a real website exists and extracts a short description.
    Returns a dict with has_website, website_url, description.
    """
    result = {
        "has_website": False,
        "website_url": "",
        "description": "",
    }

    try:
        q = f'"{name}" {suburb} Cape Town'
        search_url = f"https://www.google.com/search?q={urllib.parse.quote(q)}"
        await page.goto(search_url, wait_until="domcontentloaded", timeout=20000)
        await asyncio.sleep(random.uniform(1, 2))
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        await asyncio.sleep(0.3)

        # Collect all links and check for a real website
        for link in await page.locator("a[href]").all():
            href = await link.get_attribute("href") or ""
            if href.startswith("/url?q="):
                href = urllib.parse.unquote(href.split("/url?q=")[1].split("&")[0])
            if not href.startswith("http"):
                continue
            if is_real_website(href) and not result["has_website"]:
                result["has_website"] = True
                result["website_url"] = href
                break  # found a real website — no need to check further

        # Extract the first search snippet as a description
        desc_el = page.locator("div.VwiC3b, div.yXK7lf, span.aCOpRe").first
        if await desc_el.count() > 0:
            result["description"] = (await desc_el.inner_text()).strip()[:300]

    except Exception:
        pass

    return result 


async def scrape_one(browser: Browser, semaphore: asyncio.Semaphore, category: str, suburb: str):
    """One worker: scrapes a single category + suburb combo."""
    global completed

    async with semaphore:
        leads = []
        query = f"{category} in {suburb}, Cape Town, South Africa"
        label = f"[{category.title()} / {suburb}]"

        context = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1280, "height": 900},
            locale="en-ZA",
        )
        page = await context.new_page()

        try:
            maps_url = f"https://www.google.com/maps/search/{query.replace(' ', '+')}"
            print(f"START {label}")
            await page.goto(maps_url, wait_until="domcontentloaded", timeout=30000)
            await asyncio.sleep(random.uniform(2, 4))

            # Accept cookies popup if present
            try:
                btn = page.locator("button:has-text('Accept all'), button:has-text('Accept')")
                if await btn.count() > 0:
                    await btn.first.click()
                    await asyncio.sleep(1)
            except Exception:
                pass

            # Scroll results panel to load more listings
            panel = page.locator('div[role="feed"]')
            if await panel.count() > 0:
                for _ in range(5):
                    await panel.evaluate("el => el.scrollTop += 1500")
                    await asyncio.sleep(1)

            # Collect listing hrefs
            all_links = await page.locator('a[href*="/maps/place/"]').all()
            hrefs, seen = [], set()
            for link in all_links:
                href = await link.get_attribute("href")
                if href and href not in seen and "/maps/place/" in href:
                    seen.add(href)
                    hrefs.append(href)
                if len(hrefs) >= MAX_RESULTS_PER_SEARCH:
                    break

            print(f"{len(hrefs):>2} listings  {label}")

            for i, href in enumerate(hrefs):
                try:
                    await page.goto(href, wait_until="domcontentloaded", timeout=20000)

                    # Business name 
                    name = "Unknown"
                    for sel in NAME_SELECTORS:
                        try:
                            await page.wait_for_selector(sel, timeout=6000)
                            el = page.locator(sel).first
                            if await el.count() > 0:
                                text = (await el.inner_text()).strip()
                                if text:
                                    name = text
                                    break
                        except Exception:
                            continue
                    # URL fallback if all selectors failed
                    if name == "Unknown":
                        try:
                            import urllib.parse
                            url_part = page.url.split("/maps/place/")[1].split("/")[0]
                            name = urllib.parse.unquote_plus(url_part).replace("+", " ")
                        except Exception:
                            pass

                    # Check Google Maps for a website link
                    maps_has_website = await page.locator('a[data-item-id="authority"]').count() > 0
                    listing_url = page.url

                    # Phone
                    phone = ""
                    phone_el = page.locator('button[data-item-id*="phone"]')
                    if await phone_el.count() > 0:
                        phone = (await phone_el.first.inner_text()).strip()
                    if not phone:
                        tel = page.locator('a[href^="tel:"]')
                        if await tel.count() > 0:
                            phone = (await tel.first.inner_text()).strip()

                    # Address
                    address = ""
                    addr_el = page.locator('button[data-item-id="address"]')
                    if await addr_el.count() > 0:
                        address = (await addr_el.first.inner_text()).strip()

                    # Rating
                    rating = ""
                    rating_el = page.locator('span[aria-label*="stars"], span[aria-label*="star"]')
                    if await rating_el.count() > 0:
                        lbl = await rating_el.first.get_attribute("aria-label") or ""
                        rating = lbl.split(" ")[0]

                    # Reviews
                    reviews = ""
                    reviews_el = page.locator('span[aria-label*="review"]')
                    if await reviews_el.count() > 0:
                        lbl = await reviews_el.first.get_attribute("aria-label") or ""
                        reviews = lbl.replace(" reviews", "").replace(" review", "").strip()

                    # Google Search: verify website + get description
                    g = await google_search_business(page, name, suburb)

                    # Skip if website found on Maps OR on Google Search
                    if maps_has_website or g["has_website"]:
                        print(f"{name} — has website, skipping")
                        continue

                    lead = {
                        "company_name":        name,
                        "category":            category.title(),
                        "suburb":              suburb,
                        "phone":               phone,
                        "address":             address,
                        "rating":              rating,
                        "reviews_count":       reviews,
                        "google_maps_url":     listing_url,
                        "company_description": g["description"],
                    }
                    leads.append(lead)
                    print(f"{name}  {label}")

                except Exception as e:
                    print(f"Listing error {label}: {e}")

                await asyncio.sleep(random.uniform(1, 2))

        except Exception as e:
            print(f"Search error {label}: {e}")

        finally:
            await context.close()

        if leads:
            async with leads_lock:
                all_leads.extend(leads)
                async with csv_lock:
                    _save_csv_sync(all_leads, CSV_FILE)

        async with progress_lock:
            completed += 1
            pct = completed / total_jobs * 100
            print(f"\n DONE {label}  |  progress: {completed}/{total_jobs} ({pct:.0f}%)\n")

        return leads


# File helpers 

def _save_csv_sync(leads: list, filepath: str):
    if not leads:
        return
    with open(filepath, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=leads[0].keys())
        writer.writeheader()
        writer.writerows(leads)


def save_to_excel(leads: list, filepath: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Leads"
    headers = list(leads[0].keys())

    header_fill = PatternFill("solid", fgColor="1A1A2E")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    alt_fill    = PatternFill("solid", fgColor="E8F5E9")
    thin        = Side(style="thin", color="CCCCCC")
    border      = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.fill, c.font, c.border = header_fill, header_font, border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30

    for ri, lead in enumerate(leads, 2):
        for ci, h in enumerate(headers, 1):
            c = ws.cell(row=ri, column=ci, value=lead.get(h, ""))
            c.border    = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if ri % 2 == 0:
                c.fill = alt_fill

    col_widths = {
        "company_name": 28, "category": 18, "suburb": 18, "phone": 16,
        "address": 35, "rating": 8, "reviews_count": 10,
        "google_maps_url": 20, "company_description": 45,
    }
    for ci, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(ci)].width = col_widths.get(h, 15)
    ws.freeze_panes = "A2"

    # Summary sheet
    ws2 = wb.create_sheet("Summary")
    ws2["A1"] = "Cape Town Leads Summary"
    ws2["A1"].font = Font(bold=True, size=14)
    ws2["A3"], ws2["B3"] = "Total Leads", len(leads)
    ws2["A4"], ws2["B4"] = "Generated On", datetime.now().strftime("%Y-%m-%d %H:%M")
    ws2["A6"], ws2["B6"] = "Category", "Count"
    ws2["A6"].font = ws2["B6"].font = Font(bold=True)

    counts = defaultdict(int)
    for lead in leads:
        counts[lead["category"]] += 1
    for r, (cat, cnt) in enumerate(sorted(counts.items()), 7):
        ws2.cell(row=r, column=1, value=cat)
        ws2.cell(row=r, column=2, value=cnt)

    ws2["D6"], ws2["E6"] = "Suburb", "Count"
    ws2["D6"].font = ws2["E6"].font = Font(bold=True)
    scounts = defaultdict(int)
    for lead in leads:
        scounts[lead["suburb"]] += 1
    for r, (sub, cnt) in enumerate(sorted(scounts.items()), 7):
        ws2.cell(row=r, column=4, value=sub)
        ws2.cell(row=r, column=5, value=cnt)

    ws2.column_dimensions["A"].width = 25
    ws2.column_dimensions["B"].width = 10
    ws2.column_dimensions["D"].width = 25
    ws2.column_dimensions["E"].width = 10

    wb.save(filepath)
    print(f"Excel saved : {filepath}")


# Main

async def main():
    global total_jobs

    jobs = [(cat, sub) for cat in CATEGORIES for sub in SUBURBS]
    total_jobs = len(jobs)

    print("Cape Town Business Scraper")
    print("=" * 62)
    print(f"  Categories   : {len(CATEGORIES)}")
    print(f"  Suburbs      : {len(SUBURBS)}")
    print(f"  Total jobs   : {total_jobs}")
    print(f"  Workers      : {N_WORKERS}")
    print(f"  Max/search   : {MAX_RESULTS_PER_SEARCH}")
    print("=" * 62)
    start = time.time()

    semaphore = asyncio.Semaphore(N_WORKERS)

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        tasks = [scrape_one(browser, semaphore, cat, sub) for cat, sub in jobs]
        await asyncio.gather(*tasks, return_exceptions=True)
        await browser.close()

    elapsed = time.time() - start
    print("\n" + "=" * 62)
    print(f"  FINISHED in {elapsed/60:.1f} minutes")
    print(f"  Total leads  : {len(all_leads)}")
    print("=" * 62)

    if all_leads:
        save_to_excel(all_leads, OUTPUT_FILE)
        _save_csv_sync(all_leads, CSV_FILE)
        print(f"CSV saved   : {CSV_FILE}")
    else:
        print("  No leads found. Try adjusting categories or suburbs.")


if __name__ == "__main__":
    asyncio.run(main())
