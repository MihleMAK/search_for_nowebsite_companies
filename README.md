# Search for companies with no websites

A Python-based web scraping tool that finds businesses in Cape Town that do not have a website, and compiles them into a structured database for outreach and web design sales.

---

## Purpose

Thousands of small businesses in Cape Town operate without a website, relying only on word of mouth, Google Maps listings, or social media. This tool systematically identifies those businesses and collects their contact information, giving you a ready-made pipeline of potential clients to approach with web design services.

Rather than spending hours manually searching Google Maps suburb by suburb, this tool does it automatically — running multiple searches at the same time and filtering out any business that already has a website.

---

## Why This Is Valuable

### For You as a Web Designer
- **Targeted leads** — every business in the output has been verified to have no website, so you are never pitching to someone who already has one
- **Scale** — hundreds of leads across dozens of suburbs and categories collected in one run, far more than any manual process
- **Ready to contact** — phone numbers and addresses are collected alongside the business name, so you can call immediately
- **Organised pipeline** — output goes directly into Excel and CSV, ready to import into MySQL or any CRM

---

## How It Works

The tool runs **multiple searches simultaneously** using Python's `asyncio`, making it significantly faster than running one search at a time.

---

## Requirements

### Software
- Python 3.8 or higher
- pip (Python package manager)

### Python Packages Setup
```bash
- pip install playwright openpyxl
- playwright install chromium
- Or pip install -r requirements.txt, then playwright install chromium

```

## Configuration

At the top of the script, edit the following to control what gets scraped:

```python
CATEGORIES = [
    "spa salons",
    "hair salons",
    "plumbers",
    # add or remove as needed
]

SUBURBS = [
    "Cape Town CBD",
    "Woodstock",
    "Parow",
    # add or remove as needed
]

MAX_RESULTS_PER_SEARCH = 20   # listings checked per category + suburb
N_WORKERS              = 5    # searches running at the same time
```

### Tuning `N_WORKERS`

| Value | Speed | Risk |
|-------|-------|------|
| 3 | Slower | Safest — least chance of being blocked |
| 5 | Balanced | Recommended default |
| 8 | Faster | Higher chance of Google rate limiting |

---

### CSV Columns

| Column | Description |
|--------|-------------|
| `company_name` | Name of the business |
| `category` | Industry category searched |
| `suburb` | Suburb the business is located in |
| `phone` | Phone number listed on Google Maps |
| `address` | Physical address |
| `rating` | Google Maps star rating |
| `reviews_count` | Number of Google reviews |
| `google_maps_url` | Direct link to their Google Maps listing |
| `company_description` | Short description from Google Search results |

### Excel Summary Sheet
The Excel file includes a second sheet called **Summary** showing:
- Total leads found
- Date generated
- Breakdown of leads by category
- Breakdown of leads by suburb

---
## Challenges faced

- Unable to fetch social media links
- Unable to fetch company description 
- Getting unknown name results

---

## Important Notes

- This tool scrapes publicly available information from Google Maps and Google Search
- Do not set `N_WORKERS` above 8 — aggressive scraping can result in temporary IP blocks
- Google occasionally changes its HTML structure, which may require selector updates in future
