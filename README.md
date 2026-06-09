# CRPO Eastern Ontario Psychotherapist Scraper

Extracts Registered Psychotherapist records from the [CRPO Public Register](https://my.crpo.ca/publicregister) for selected Eastern Ontario cities.

## Setup

```powershell
cd crpo-scraper
.\.python\python.exe -m pip install -r requirements.txt
.\.python\Scripts\playwright.exe install chromium
```

## Run

Scrape all target cities:

```powershell
.\.python\python.exe scraper.py
```

Test one city:

```powershell
.\.python\python.exe scraper.py --city Manotick
```

Resume after interruption:

```powershell
.\.python\python.exe scraper.py --resume
```

## Output

- `eastern_ontario_psychotherapists.csv`
- `eastern_ontario_psychotherapists.xlsx`
- `checkpoint.json` (progress file for resume support)

## Target Cities

Ottawa, Kanata, Gloucester, Nepean, Orleans, Barrhaven, Manotick, Rockland, Embrun, Casselman, Kemptville, Carleton Place, Arnprior, Perth, Brockville, Pembroke

## Notes

- The scraper uses Playwright because the CRPO site is an ASP.NET/Telerik application that loads profile details dynamically.
- Progress is saved after each profile so long runs can be resumed safely.
- Duplicate registrants found in multiple city searches are deduplicated by registration number.
