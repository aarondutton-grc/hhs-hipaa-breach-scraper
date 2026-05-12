# HHS HIPAA Breach Portal Scraper

A Python tool for scraping, enriching, and exporting HIPAA breach data from the HHS Office for Civil Rights Breach Portal — public data mandated by the HITECH Act (§13402(e)(4)).

**Author:** Aaron Dutton  
**License:** MIT  
**Source:** [ocrportal.hhs.gov/ocr/breach/breach_report_hip.jsf](https://ocrportal.hhs.gov/ocr/breach/breach_report_hip.jsf)

---

## Overview

The HHS OCR Breach Portal publishes all HIPAA breaches affecting 500 or more individuals. The portal has two tabs:

| Tab | Contents | Record Count |
|---|---|---|
| Under Investigation | Open cases from the last 24 months | ~715 |
| Archive | All resolved cases back to 2009 | ~6,900+ |

This scraper handles the portal's JSF (JavaServer Faces) session management, multipart form submissions, and paginator AJAX requests — fetching all records across both tabs with a polite request delay.

---

## Requirements

```bash
pip install requests beautifulsoup4 pandas openpyxl lxml
```

---

## Quick Start

```bash
# First 100 open investigations, CSV output
python hhs_breach_scraper.py

# Full archive dataset, Excel output with summary (~140 seconds)
python hhs_breach_scraper.py --tab archive --all-pages --format excel --summary
```

---

## Usage Examples

### Investigation Tab (open cases, last 24 months)

```bash
# First 100 records, CSV
python hhs_breach_scraper.py

# All ~715 records, Excel with analytics summary (~16s, 8 requests)
python hhs_breach_scraper.py --all-pages --format excel --summary

# Q1 2026 only
python hhs_breach_scraper.py --all-pages --from 2026-01-01 --to 2026-03-31 --format excel
```

### Archive Tab (resolved cases, back to 2009)

```bash
# First 100 resolved cases
python hhs_breach_scraper.py --tab archive --format excel --summary

# Full archive dataset (~140s, 70 requests)
python hhs_breach_scraper.py --tab archive --all-pages --format excel --summary

# All 2024 resolved breaches
python hhs_breach_scraper.py --tab archive --all-pages --from 2024-01-01 --to 2024-12-31 --format excel --summary
```

### Manual File Mode (recommended for web_description field)

The portal's CSV export includes the `web_description` field; live scraping does not. For full data, download manually and use `--file`:

1. Go to [the portal](https://ocrportal.hhs.gov/ocr/breach/breach_report_hip.jsf)
2. Select the tab you want
3. Click the CSV icon above the results table
4. Save the file and run:

```bash
python hhs_breach_scraper.py --file breach_report.csv --format excel --summary
python hhs_breach_scraper.py --file breach_report.csv --from 2026-01-01 --to 2026-03-31
python hhs_breach_scraper.py --file breach_report.csv --format json
```

### Other Options

```bash
# JSON output for downstream processing
python hhs_breach_scraper.py --all-pages --format json

# Custom output filename (timestamp always appended)
python hhs_breach_scraper.py --output q1_2026_breaches --format excel

# Reduce server load
python hhs_breach_scraper.py --tab archive --all-pages --delay 5.0 --format excel

# Verbose progress output
python hhs_breach_scraper.py --all-pages --verbose --format excel --summary

# Debug: save raw HTTP responses for troubleshooting
python hhs_breach_scraper.py --debug --verbose

# Combine flags
python hhs_breach_scraper.py --tab archive --all-pages --from 2023-01-01 --to 2023-12-31 --output 2023_archive --format excel --summary --verbose
```

---

## All Options

| Flag | Description | Default |
|---|---|---|
| `--tab` | `investigation` or `archive` | `investigation` |
| `--all-pages` | Fetch all records, not just first 100 | off |
| `--from DATE` | Start date inclusive (`YYYY-MM-DD` or `MM/DD/YYYY`) | none |
| `--to DATE` | End date inclusive (`YYYY-MM-DD` or `MM/DD/YYYY`) | none |
| `--output FILENAME` | Base output filename (timestamp always appended) | `hhs_breaches` |
| `--format` | `csv`, `json`, or `excel` | `csv` |
| `--file FILEPATH` | Parse a locally downloaded CSV/Excel instead of scraping | none |
| `--delay SECONDS` | Seconds between requests | `2.0` |
| `--summary` | Print analytics to console after export | off |
| `--verbose` / `-v` | Print step-by-step progress | off |
| `--debug` | Save raw HTTP responses to `debug_*.txt` files | off |

---

## Output Columns

| Column | Description |
|---|---|
| `name_of_covered_entity` | Entity that reported the breach |
| `state` | Two-letter state code |
| `covered_entity_type` | Healthcare Provider / Health Plan / Business Associate / Healthcare Clearing House |
| `individuals_affected_int` | Number of individuals affected (integer) |
| `breach_submission_date` | Date reported to HHS (`MM/DD/YYYY`) |
| `breach_year` | Extracted year (integer) |
| `breach_month` | Extracted month (integer) |
| `type_of_breach` | Hacking/IT Incident, Theft, Unauthorized Access/Disclosure, etc. |
| `location_of_breached_information` | Network Server, Email, Paper/Films, etc. |
| `business_associate_present` | Yes / No |
| `is_hacking` | `True` if `type_of_breach` contains "Hacking" |
| `is_large_breach` | `True` if `individuals_affected_int` >= 500,000 |
| `web_description` | Free-text summary (populated via `--file` mode only) |

Output filenames always include a timestamp — e.g. `hhs_breaches_20260510_143022.xlsx` — so repeated runs never overwrite each other and files open in Excel are never blocked.

---

## Sample Summary Output

```
============================================================
  HHS BREACH PORTAL — SCRAPE SUMMARY
============================================================
  Total breach records      : 6,833
  Total individuals affected: 669,251,162

  By Covered Entity Type:
    Healthcare Provider                  4966
    Business Associate                    984
    Health Plan                           863
    Healthcare Clearing House              15

  By Type of Breach:
    Hacking/IT Incident                  3806
    Unauthorized Access/Disclosure       1539
    Theft                                 991
    Loss                                  213
    Improper Disposal                     114

  Top 10 Largest Breaches (by individuals affected):
    Anthem Inc.                          78,800,000  (02/13/2015)
    Welltok, Inc.                        14,782,887  (11/06/2023)
    Kaiser Foundation Health Plan, Inc.  13,400,000  (04/12/2024)
    ...
============================================================
```

---

## How It Works

The portal is a JSF (JavaServer Faces) application. Standard `requests.get()` alone is insufficient — the scraper handles:

1. **Session establishment** — GET the portal to capture `JSESSIONID` cookie, `ViewState` token, form action URL (which embeds the session ID), and all required hidden form fields
2. **Tab activation** — POST a `tabChange` event using `multipart/form-data` encoding (matching exactly what the browser sends) with the tab index and panel component ID
3. **Pagination** — POST paginator events with `reportResultTable_first` offsets, also as multipart, with `ocrForm:j_idt31_activeIndex` to maintain tab context across pages
4. **Response parsing** — handles two response formats: full-page HTML (tab switch) and bare `<tr>` row fragments (paginator), with deduplication across pages

---

## Notes

- **Public data** — mandated by HITECH Act §13402(e)(4); no authentication required
- **Threat actor attribution** — not included in HHS data; cross-reference with [CISA KEV](https://www.cisa.gov/known-exploited-vulnerabilities-catalog), [HHS HC3 advisories](https://www.hhs.gov/about/agencies/asa/ocio/hc3/index.html), or news sources
- **Blank fields** — older archive entries (pre-2015) may have empty `covered_entity_type` or `type_of_breach`; this is an HHS data issue, not a scraper bug
- **Request rate** — default 2-second delay between requests; increase with `--delay` if you see errors
- **Full archive runtime** — ~140 seconds at default delay (70 pages × 2s)

---

## Skills Demonstrated

- HTTP session management and JSF/PrimeFaces reverse engineering
- Multipart form data construction from browser DevTools payload capture
- HTML parsing with BeautifulSoup handling multiple response formats
- pandas data cleaning, enrichment, and multi-format export
- CLI design with argparse including date filtering and pagination
- Defensive coding for government portal edge cases (BOM encoding, illegal Excel characters, JSF component ID headers, NaN handling)
