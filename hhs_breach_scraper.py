"""
HHS OCR HIPAA Breach Portal Scraper
-------------------------------------

Author: Aaron Dutton
License: MIT

Source:
    https://ocrportal.hhs.gov/ocr/breach/breach_report_hip.jsf

Description:
    Scrapes the HHS Office for Civil Rights HIPAA Breach Portal for breach
    data reported under the HITECH Act (500+ individual breaches) and exports
    it to CSV, JSON, or Excel with enriched/computed columns.

    The portal has two tabs:
      - Under Investigation  open cases from the last 24 months (~715 records)
      - Archive              all resolved cases back to 2009 (~6,900+ records)

    Output columns:
      name_of_covered_entity            entity that reported the breach
      state                             two-letter state code
      covered_entity_type               Healthcare Provider / Health Plan /
                                        Business Associate / Healthcare Clearing House
      individuals_affected_int          number of individuals affected (integer)
      breach_submission_date            date reported to HHS (MM/DD/YYYY)
      breach_year                       extracted year (integer)
      breach_month                      extracted month (integer)
      type_of_breach                    Hacking/IT Incident, Theft,
                                        Unauthorized Access/Disclosure, etc.
      location_of_breached_information  Network Server, Email, Paper/Films, etc.
      business_associate_present        Yes / No
      is_hacking                        True if type_of_breach contains "Hacking"
      is_large_breach                   True if individuals_affected_int >= 500,000
      web_description                   free-text summary (populated via --file
                                        mode only; blank when scraped live)

Requirements:
    pip install requests beautifulsoup4 pandas openpyxl lxml

-------------------------------------------------------------------------------
USAGE EXAMPLES
-------------------------------------------------------------------------------

  BASIC — first 100 records, Under Investigation tab, CSV output:
    python hhs_breach_scraper.py

  EXCEL WITH SUMMARY — first 100 records plus console analytics:
    python hhs_breach_scraper.py --format excel --summary

  ALL INVESTIGATION RECORDS — all ~715 open cases (~16s, 8 requests):
    python hhs_breach_scraper.py --all-pages --format excel --summary

  ARCHIVE TAB — first 100 resolved/closed cases only:
    python hhs_breach_scraper.py --tab archive --format excel --summary

  FULL ARCHIVE DATASET — all ~6,900 resolved cases (~140s, 70 requests):
    python hhs_breach_scraper.py --tab archive --all-pages --format excel --summary

  DATE RANGE — filter by breach submission date (applies after scraping):
    python hhs_breach_scraper.py --from 2026-01-01 --to 2026-03-31 --format excel
    python hhs_breach_scraper.py --from 2026-04-01 --format excel --summary
    python hhs_breach_scraper.py --all-pages --from 2025-01-01 --to 2025-12-31 --format excel

  ARCHIVE + DATE RANGE — resolved breaches for a specific year:
    python hhs_breach_scraper.py --tab archive --all-pages --from 2024-01-01 --to 2024-12-31 --format excel --summary

  JSON OUTPUT — machine-readable format for downstream processing:
    python hhs_breach_scraper.py --all-pages --format json

  CUSTOM OUTPUT FILENAME — base name without extension:
    python hhs_breach_scraper.py --output q1_2026_breaches --format excel

  REDUCE SERVER LOAD — increase delay between requests:
    python hhs_breach_scraper.py --tab archive --all-pages --delay 5.0 --format excel

  PARSE A LOCALLY DOWNLOADED FILE — skip scraping entirely:
    1. Go to https://ocrportal.hhs.gov/ocr/breach/breach_report_hip.jsf
    2. Select the tab you want (Under Investigation or Archive)
    3. Click the CSV icon above the results table and save the file
    4. Run:
    python hhs_breach_scraper.py --file breach_report.csv --format excel --summary
    python hhs_breach_scraper.py --file breach_report.csv --from 2026-01-01 --to 2026-03-31
    python hhs_breach_scraper.py --file breach_report.csv --format json

    NOTE: The --file mode is recommended when you want web_description populated.
    The portal CSV export includes that field; live scraping does not.
    It is also faster and avoids making repeated HTTP requests.

  VERBOSE — print step-by-step progress for all operations:
    python hhs_breach_scraper.py --all-pages --verbose --format excel --summary

  DEBUG — save raw HTTP responses to .txt files for troubleshooting:
    python hhs_breach_scraper.py --debug --verbose
    Writes: debug_initial.txt, debug_tab_raw.txt, debug_tab_unwrapped.txt

  COMBINE MULTIPLE OPTIONS — all flags work together:
    python hhs_breach_scraper.py --tab archive --all-pages --from 2023-01-01 --to 2023-12-31 --output 2023_archive --format excel --summary --verbose

-------------------------------------------------------------------------------
ALL OPTIONS
-------------------------------------------------------------------------------

  --tab {investigation,archive}   Tab to scrape (default: investigation)
  --all-pages                     Paginate through all records, not just the
                                  first 100. ~8 requests for investigation,
                                  ~70 requests for archive.
  --from DATE                     Start date, inclusive (YYYY-MM-DD or MM/DD/YYYY)
  --to   DATE                     End date, inclusive  (YYYY-MM-DD or MM/DD/YYYY)
  --output FILENAME               Output base name without extension
                                  (default: hhs_breaches). A timestamp is always
                                  appended: hhs_breaches_20260510_143022.xlsx
  --format {csv,json,excel}       Output format (default: csv)
  --file FILEPATH                 Parse a locally saved CSV/Excel instead of
                                  scraping. Supports --from, --to, --format,
                                  --output, and --summary.
  --delay SECONDS                 Seconds between requests (default: 2.0).
                                  Increase to reduce load on the HHS server.
  --summary                       Print analytics to console after export:
                                  record count, individuals affected, breakdown
                                  by entity type and breach type, top 10 largest.
  --verbose, -v                   Print step-by-step progress during scraping.
  --debug                         Save raw HTTP responses to debug_*.txt files
                                  for troubleshooting parse failures.

-------------------------------------------------------------------------------
NOTES
-------------------------------------------------------------------------------

  - The portal is public data mandated by HITECH Act §13402(e)(4).
  - Threat actor attribution is NOT included in HHS breach data.
    Cross-reference with CISA KEV, HC3 advisories, or news sources for that.
  - Output filenames always include a timestamp so repeated runs never
    overwrite each other and files open in Excel are never locked.
  - The portal's "Under Investigation" tab covers the last 24 months only.
    Use --tab archive for older resolved cases going back to 2009.
  - The full archive (~6,900 records) takes ~140 seconds at the default
    2-second delay. Use --delay 3.0 or higher if you see errors.
  - web_description is only populated via --file mode (manually downloaded
    CSV). Live scraping does not include this field.
  - Records with blank covered_entity_type or type_of_breach are older
    archive entries with incomplete HHS data — not a scraper bug.

"""

import argparse
import json
import re
import time
import sys
import warnings
from datetime import datetime
from pathlib import Path

import requests
from bs4 import BeautifulSoup, XMLParsedAsHTMLWarning
import pandas as pd

warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

BASE_URL = "https://ocrportal.hhs.gov"
BREACH_URL = f"{BASE_URL}/ocr/breach/breach_report_hip.jsf"

# JSF action IDs observed in the portal's HTML source.
# "j_idt31" is the tab panel component; update these if HHS changes the markup.
TAB_ACTION_IDS = {
    "investigation": "ocrForm:j_idt31:underInvestigationTab",
    "archive":       "ocrForm:j_idt31:archiveTab",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": BREACH_URL,
}

# Expected column names in the breach table (in order)
COLUMN_NAMES = [
    "name_of_covered_entity",
    "state",
    "covered_entity_type",
    "individuals_affected",
    "breach_submission_date",
    "type_of_breach",
    "location_of_breached_information",
    "business_associate_present",
    "web_description",
]


# ---------------------------------------------------------------------------
# Session + Page Fetching
# ---------------------------------------------------------------------------

def make_session() -> requests.Session:
    """Create a requests Session with browser-like headers."""
    session = requests.Session()
    session.headers.update(HEADERS)
    return session


def fetch_initial_page(
    session: requests.Session,
    verbose: bool = False,
    debug: bool = False,
) -> tuple[str, str, str, dict]:
    """GET the portal, return (jsessionid, viewstate, form_action_url, hidden_fields)."""
    if verbose:
        print(f"[→] GET {BREACH_URL}")
    resp = session.get(BREACH_URL, timeout=30)
    resp.raise_for_status()
    if debug:
        Path("debug_initial.txt").write_text(resp.text, encoding="utf-8")
        print(f"[debug] Initial page → debug_initial.txt ({len(resp.text):,} bytes)")
    soup = BeautifulSoup(resp.text, "lxml")
    viewstate_tag = soup.find("input", {"name": "javax.faces.ViewState"})
    if not viewstate_tag:
        raise ValueError("Could not find javax.faces.ViewState in the page.")
    viewstate  = viewstate_tag["value"]
    jsessionid = session.cookies.get("JSESSIONID", "")
    form_tag   = soup.find("form", {"id": "ocrForm"})
    if form_tag and form_tag.get("action"):
        raw = form_tag["action"]
        form_action_url = (BASE_URL + raw) if raw.startswith("/") else raw
    else:
        form_action_url = BREACH_URL
    hidden_fields = {}
    for inp in soup.find_all("input", {"type": "hidden"}):
        name  = inp.get("name")
        value = inp.get("value", "")
        if name and name != "javax.faces.ViewState":
            hidden_fields[str(name)] = str(value) if value else ""
    if verbose:
        print(f"[✓] Session established. JSESSIONID={jsessionid[:12]}...")
        print(f"[✓] ViewState captured ({len(viewstate)} chars)")
        print(f"[i] Form action: {form_action_url}")
        print(f"[i] Content-type: {resp.headers.get('Content-Type','?')}")
    return jsessionid, viewstate, form_action_url, hidden_fields

def unwrap_jsf_response(text: str, verbose: bool = False) -> str:
    """
    JSF AJAX responses are XML envelopes, not plain HTML. They look like:

        <?xml version="1.0" encoding="UTF-8"?>
        <partial-response>
          <changes>
            <update id="ocrForm:..."><![CDATA[ ...full HTML page... ]]></update>
            <update id="javax.faces.ViewState">...</update>
          </changes>
        </partial-response>

    We need to extract the HTML content from the CDATA sections inside the
    largest <update> block (the one that contains the rendered page HTML).
    If the response isn't a JSF XML envelope, return it unchanged.
    """
    stripped = text.strip()
    if not stripped.startswith("<?xml") and "<partial-response>" not in stripped:
        return text  # plain HTML, no unwrapping needed

    if verbose:
        print("[i] JSF XML envelope detected — extracting embedded HTML")

    # Pull all CDATA blocks from <update> elements
    # The page content lives in the block that contains a <table> or <form>
    cdata_blocks = re.findall(r"<!\[CDATA\[(.*?)\]\]>", text, re.DOTALL)

    # Pick the largest CDATA block — that's the rendered page HTML
    if cdata_blocks:
        best = max(cdata_blocks, key=len)
        if verbose:
            print(f"[✓] Extracted {len(best):,} chars of HTML from JSF envelope")
        return best

    # Fallback: strip XML tags and return whatever text is left
    if verbose:
        print("[!] No CDATA blocks found — stripping XML tags as fallback")
    return re.sub(r"<[^>]+>", " ", text)


def fetch_tab_data(
    session: requests.Session,
    tab: str,
    viewstate: str,
    post_url: str,
    hidden_fields: dict,
    delay: float = 2.0,
    verbose: bool = False,
    debug: bool = False,
) -> tuple[str, str]:
    """POST a tabChange to activate the requested tab. Returns (html, viewstate)."""
    action_id  = TAB_ACTION_IDS.get(tab)
    if not action_id:
        raise ValueError(f"Unknown tab: {tab!r}")
    tab_index  = {"investigation": "0", "archive": "1"}[tab]
    if verbose:
        print(f"[→] POST tabChange → {action_id}")
    payload = {
        "javax.faces.partial.ajax":         "true",
        "javax.faces.source":               "ocrForm:j_idt31",
        "javax.faces.partial.execute":      "ocrForm:j_idt31",
        "javax.faces.partial.render":       "ocrForm:breachReports ocrForm:results",
        "javax.faces.behavior.event":       "tabChange",
        "javax.faces.partial.event":        "tabChange",
        "ocrForm:j_idt31_newTab":           action_id,
        "ocrForm:j_idt31_tabindex":         tab_index,
        "ocrForm":                          "ocrForm",
        "ocrForm:j_idt31_activeIndex":      tab_index,
        "ocrForm:reportResultTable_rppDD":  "100",
        "ocrForm:reportResultTable_rowExpansionState": hidden_fields.get(
            "ocrForm:reportResultTable_rowExpansionState", ""),
        "javax.faces.ViewState":            viewstate,
    }
    time.sleep(delay)
    resp = session.post(post_url, files={k: (None, v) for k, v in payload.items()}, timeout=60)
    resp.raise_for_status()
    if debug:
        Path("debug_tab_raw.txt").write_text(resp.text, encoding="utf-8")
        print(f"[debug] Tab response → debug_tab_raw.txt ({len(resp.text):,} bytes)")
    if verbose:
        print(f"[✓] Tab response: {len(resp.text):,} bytes ({resp.headers.get('Content-Type','?')})")
    html = unwrap_jsf_response(resp.text, verbose=verbose)
    if debug:
        Path("debug_tab_unwrapped.txt").write_text(html, encoding="utf-8")
    updated_vs = _extract_viewstate_from_jsf(resp.text) or viewstate
    return html, updated_vs

def _extract_viewstate_from_jsf(xml_text: str) -> str | None:
    """Pull the updated ViewState value out of a JSF partial-response XML."""
    match = re.search(
        r'<update id="javax\.faces\.ViewState[^"]*">(.*?)</update>',
        xml_text,
        re.DOTALL,
    )
    if match:
        vs = match.group(1).strip()
        # Strip CDATA wrapper if present
        vs = re.sub(r"<!\[CDATA\[(.*?)\]\]>", r"\1", vs, flags=re.DOTALL).strip()
        return vs or None
    return None


def _html_has_breach_table(html: str) -> bool:
    """Quick check: does this HTML contain a data tbody with 10-column rows?"""
    from bs4 import BeautifulSoup as _BS
    soup = _BS(html, "lxml")
    for tbody in soup.find_all("tbody"):
        first_row = tbody.find("tr")
        if first_row and len(first_row.find_all("td")) >= 9:
            return True
    return False


# ---------------------------------------------------------------------------
# Parsing
# ---------------------------------------------------------------------------


def parse_breach_table(html: str, verbose: bool = False) -> list[dict]:
    """
    Parse breach records from portal HTML.

    Handles two formats returned by the portal:

    Format A — Full page (initial load / tab switch):
      Contains <table><tbody>...<tr>...</tr></tbody></table>.
      Two <tbody> tags: first is an info panel (1 td/row), second has data
      rows (10 td/row). We find the correct tbody by cell count.

    Format B — Row fragment (paginator response):
      Returns only bare <tr>...</tr> elements with no <tbody> or <table>
      wrapper. 100 rows, 10 cells each, same column order as Format A.

    Returns:
        List of dicts, one per breach record.
    """
    soup = BeautifulSoup(html, "lxml")

    # Format A: find tbody with data rows (>= 9 tds per row)
    rows = []
    for tbody in soup.find_all("tbody"):
        first_row = tbody.find("tr")
        if first_row and len(first_row.find_all("td")) >= 9:
            rows = tbody.find_all("tr")
            break

    # Format B: bare <tr> elements with no tbody wrapper (paginator response)
    if not rows:
        rows = [r for r in soup.find_all("tr") if len(r.find_all("td")) >= 9]

    if not rows:
        if verbose:
            print("[!] Could not locate breach data rows in the response.")
        return []

    if verbose:
        print(f"[✓] Found {len(rows)} rows in the breach table")

    records = []
    for row in rows:
        cells = row.find_all("td")
        data_cells = cells[1:] if cells else []  # skip expand/collapse icon cell

        if len(data_cells) < len(COLUMN_NAMES):
            data_cells += [None] * (len(COLUMN_NAMES) - len(data_cells))

        record = {}
        for i, col in enumerate(COLUMN_NAMES):
            cell = data_cells[i] if i < len(data_cells) else None
            record[col] = cell.get_text(strip=True) if cell else ""

        if record.get("name_of_covered_entity"):
            records.append(record)

    return records


def parse_static_table(html: str, verbose: bool = False) -> list[dict]:
    """
    Alternate parser: scrapes the initial page load (no AJAX).
    Useful when the POST returns the full page rather than a partial update.
    """
    return parse_breach_table(html, verbose=verbose)


# ---------------------------------------------------------------------------
# Data Enrichment
# ---------------------------------------------------------------------------

def filter_by_date(
    records: list[dict],
    date_from: str | None = None,
    date_to: str | None = None,
    verbose: bool = False,
) -> list[dict]:
    """Filter records to a date range by breach_submission_date (MM/DD/YYYY)."""
    if not date_from and not date_to:
        return records
    def _parse(s):
        for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y"):
            try: return datetime.strptime(s, fmt)
            except ValueError: pass
        raise ValueError(f"Unrecognised date format: {s!r}. Use YYYY-MM-DD or MM/DD/YYYY.")
    dt_from = _parse(date_from) if date_from else None
    dt_to   = _parse(date_to)   if date_to   else None
    filtered, skipped = [], 0
    for r in records:
        try:
            dt = datetime.strptime(r.get("breach_submission_date",""), "%m/%d/%Y")
        except ValueError:
            skipped += 1; continue
        if dt_from and dt < dt_from: continue
        if dt_to   and dt > dt_to:   continue
        filtered.append(r)
    if verbose:
        print(f"[✓] Date filter: {len(filtered)} kept, "
              f"{len(records)-len(filtered)-skipped} excluded, {skipped} unparseable")
    return filtered


def enrich_records(records: list[dict]) -> list[dict]:
    """
    Add computed/cleaned fields to each record.
      - individuals_affected_int: integer version of the affected count
      - breach_year / breach_month: extracted from submission date
      - is_hacking: boolean flag for Hacking/IT Incident breaches
      - is_large_breach: True if 500,000+ individuals affected
    """
    import math as _math

    for r in records:
        # Clean individuals_affected → int
        # pandas may produce float (NaN) for blank/numeric cells in CSV mode
        val = r.get("individuals_affected", "")
        if val is None or (isinstance(val, float) and _math.isnan(val)):
            raw = ""
        else:
            raw = str(val).replace(",", "").strip().rstrip(".0") if str(val).endswith(".0") else str(val).replace(",", "").strip()
        try:
            r["individuals_affected_int"] = int(float(raw)) if raw else None
        except (ValueError, OverflowError):
            r["individuals_affected_int"] = None

        # Parse date → year/month
        raw_date = r.get("breach_submission_date", "")
        if not isinstance(raw_date, str):
            raw_date = str(raw_date) if raw_date else ""
        try:
            dt = datetime.strptime(raw_date, "%m/%d/%Y")
            r["breach_year"] = dt.year
            r["breach_month"] = dt.month
        except ValueError:
            r["breach_year"] = None
            r["breach_month"] = None

        # Convenience flags
        r["is_hacking"] = "Hacking" in str(r.get("type_of_breach", ""))
        affected = r["individuals_affected_int"] or 0
        r["is_large_breach"] = affected >= 500_000

    return records


# ---------------------------------------------------------------------------
# Export
# ---------------------------------------------------------------------------

def export_records(records: list[dict], output_path: str, fmt: str, verbose: bool = False):
    """Export records to CSV, JSON, or Excel.

    Always timestamps the filename so repeated runs never overwrite each other
    and files open in Excel are never locked.
    """
    illegal = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')

    def _clean_df(df: pd.DataFrame) -> pd.DataFrame:
        """Strip illegal XML/Excel characters from all string cells."""
        return df.apply(
            lambda col: col.map(
                lambda v: illegal.sub('', v) if isinstance(v, str) else v
            )
        )

    df = pd.DataFrame(records)
    df = df.fillna("")

    # Column ordering
    column_order = [
        "name_of_covered_entity", "state", "covered_entity_type",
        "individuals_affected_int", "breach_submission_date",
        "breach_year", "breach_month", "type_of_breach",
        "location_of_breached_information", "business_associate_present",
        "is_hacking", "is_large_breach", "web_description",
    ]
    df = df[[c for c in column_order if c in df.columns]]

    fmt = fmt.lower()
    ext_map = {"csv": ".csv", "json": ".json", "excel": ".xlsx", "xlsx": ".xlsx"}
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base  = Path(output_path)
    path  = base.with_name(f"{base.stem}_{stamp}").with_suffix(ext_map.get(fmt, f".{fmt}"))

    def _write():
        if fmt == "csv":
            _clean_df(df).to_csv(path, index=False)
        elif fmt == "json":
            df.to_json(path, orient="records", indent=2)
        elif fmt in ("excel", "xlsx"):
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                _clean_df(df).to_excel(writer, index=False, sheet_name="HHS Breaches")
                ws = writer.sheets["HHS Breaches"]
                for col in ws.columns:
                    max_len = max((len(str(c.value)) for c in col if c.value), default=10)
                    ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 60)
        else:
            raise ValueError(f"Unsupported format: {fmt!r}")

    try:
        _write()
    except PermissionError:
        stamp2 = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = base.with_name(f"{base.stem}_{stamp2}_retry").with_suffix(ext_map.get(fmt, f".{fmt}"))
        print(f"[!] Permission denied — retrying as: {path}")
        _write()

    if verbose:
        print(f"[✓] Exported {len(records):,} records → {path}")

    return str(path)


# ---------------------------------------------------------------------------
# Summary / Analytics
# ---------------------------------------------------------------------------

def print_summary(records: list[dict]):
    """Print a brief analytics summary to stdout."""
    if not records:
        print("No records to summarize.")
        return

    df = pd.DataFrame(records)
    total = len(df)
    total_affected = df["individuals_affected_int"].dropna().sum()

    print("\n" + "=" * 60)
    print("  HHS BREACH PORTAL — SCRAPE SUMMARY")
    print("=" * 60)
    print(f"  Total breach records      : {total:,}")
    print(f"  Total individuals affected: {int(total_affected):,}")
    print()

    # By entity type
    print("  By Covered Entity Type:")
    for etype, count in df["covered_entity_type"].value_counts().items():
        print(f"    {etype:<35} {count:>5}")
    print()

    # By breach type
    print("  By Type of Breach:")
    for btype, count in df["type_of_breach"].value_counts().items():
        print(f"    {btype:<35} {count:>5}")
    print()

    # Top 10 by individuals affected
    print("  Top 10 Largest Breaches (by individuals affected):")
    top10 = (
        df.dropna(subset=["individuals_affected_int"])
          .nlargest(10, "individuals_affected_int")
          [["name_of_covered_entity", "state", "individuals_affected_int", "breach_submission_date"]]
    )
    for _, row in top10.iterrows():
        name = row["name_of_covered_entity"][:38]
        print(f"    {name:<40} {int(row['individuals_affected_int']):>10,}  ({row['breach_submission_date']})")
    print("=" * 60)


# ---------------------------------------------------------------------------
# Fallback: Manual Download Instructions
# ---------------------------------------------------------------------------

MANUAL_INSTRUCTIONS = """
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  HHS Portal Blocked Automated Access
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  The portal requires a real browser session. To download
  the data manually:

  1. Open your browser and go to:
       https://ocrportal.hhs.gov/ocr/breach/breach_report_hip.jsf

  2. Wait for the table to load (it auto-populates).

  3. Click the CSV icon (📄) above the results table.

  4. Save the file, then run this script in parse-file mode:

       python hhs_breach_scraper.py --file breaches.csv

  The parse-file mode will enrich, clean, and re-export the data.
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
"""


# ---------------------------------------------------------------------------
# Parse-File Mode (for manually downloaded CSV/Excel from the portal)
# ---------------------------------------------------------------------------

def parse_local_file(file_path: str, verbose: bool = False) -> list[dict]:
    """
    Parse a locally saved CSV or Excel file downloaded from the HHS portal.
    Maps the portal's column headers to our internal field names.
    """
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path, dtype=str, encoding="utf-8-sig")  # handle BOM
    elif path.suffix.lower() in (".xlsx", ".xls"):
        df = pd.read_excel(path, dtype=str)
    else:
        raise ValueError(f"Unsupported file type: {path.suffix}")

    if verbose:
        print(f"[✓] Loaded {len(df)} rows from {file_path}")
        print(f"    Columns: {list(df.columns)}")

    # Normalize column names → internal keys
    # The portal exports JSF component IDs instead of readable names for
    # columns 0 (Name of Covered Entity) and 7 (Business Associate Present)
    col_map = {
        "Name of Covered Entity":           "name_of_covered_entity",
        "State":                            "state",
        "Covered Entity Type":              "covered_entity_type",
        "Individuals Affected":             "individuals_affected",
        "Breach Submission Date":           "breach_submission_date",
        "Type of Breach":                   "type_of_breach",
        "Location of Breached Information": "location_of_breached_information",
        "Business Associate Present":       "business_associate_present",
        "Web Description":                  "web_description",
    }
    # Also map any JSF component ID headers (e.g. javax.faces.component.UIPanel@xxxxxxxx)
    # by matching on column position for the two affected columns
    cols = list(df.columns)
    if cols and "javax.faces" in str(cols[0]):
        col_map[cols[0]] = "name_of_covered_entity"
    if len(cols) > 7 and "javax.faces" in str(cols[7]):
        col_map[cols[7]] = "business_associate_present"
    df = df.rename(columns={k: v for k, v in col_map.items() if k in df.columns})

    # If name column still missing, try matching by position (portal export quirk)
    if "name_of_covered_entity" not in df.columns and len(df.columns) >= 1:
        if verbose:
            print(f"    [!] Expected columns not found — attempting positional mapping")
            print(f"    First row sample: {df.iloc[0].tolist()[:5]}")
        positional = {
            0: "name_of_covered_entity",
            1: "state",
            2: "covered_entity_type",
            3: "individuals_affected",
            4: "breach_submission_date",
            5: "type_of_breach",
            6: "location_of_breached_information",
            7: "business_associate_present",
            8: "web_description",
        }
        df = df.rename(columns={df.columns[i]: name
                                 for i, name in positional.items()
                                 if i < len(df.columns)})

    # Ensure all expected columns exist
    for col in COLUMN_NAMES:
        if col not in df.columns:
            df[col] = ""

    df = df[COLUMN_NAMES]

    # Replace database null sentinels and NaN with empty string
    df = df.fillna("").replace({"\\N": "", "\\\\N": ""}, regex=False)

    records = df.to_dict(orient="records")

    if verbose:
        print(f"    Sample entity names: {[r['name_of_covered_entity'] for r in records[:3]]}")

    return records


def _get_total_row_count(html: str) -> int | None:
    """
    Extract the total record count from the portal HTML.
    Tries two patterns:
      1. Paginator text: "(Displaying 1 - 100 of 4182)"
      2. PrimeFaces JS config: "rowCount:4182"
    Returns the larger of the two if both match.
    """
    totals = []
    m1 = re.search(r"Displaying \d+ - \d+ of (\d+)", html)
    if m1:
        totals.append(int(m1.group(1)))
    m2 = re.search(r"rowCount:(\d+)", html)
    if m2:
        totals.append(int(m2.group(1)))
    return max(totals) if totals else None


def fetch_all_pages(
    session: requests.Session,
    initial_html: str,
    viewstate: str,
    post_url: str,
    tab_index: str = "0",
    delay: float = 2.0,
    verbose: bool = False,
    known_total: int | None = None,
) -> list[str]:
    """
    Paginate through all pages of the breach table.

    Returns a list of HTML strings — index 0 is initial_html (page 1,
    already parsed by the caller), indices 1-N are fetched via POST.
    """
    total = known_total or _get_total_row_count(initial_html)
    rows_per_page = 100

    if total is None:
        if verbose:
            print("[!] Could not determine total record count — returning first page only")
        return [initial_html]

    total_pages = (total + rows_per_page - 1) // rows_per_page
    print(f"  Paginating: {total:,} records across {total_pages} pages "
          f"(~{total_pages * delay:.0f}s at {delay}s/request)")

    pages = [initial_html]

    for page_num in range(1, total_pages):
        first_row = page_num * rows_per_page
        row_end   = min(first_row + rows_per_page, total)

        bar_filled = int(page_num / (total_pages - 1) * 20) if total_pages > 1 else 20
        bar = "█" * bar_filled + "░" * (20 - bar_filled)
        pct = int(page_num / total_pages * 100)
        print(f"\r  [{bar}] {pct:>3}%  page {page_num + 1}/{total_pages}  "
              f"rows {first_row + 1}–{row_end}", end="", flush=True)

        payload = {
            "javax.faces.partial.ajax":                 "true",
            "javax.faces.source":                       "ocrForm:reportResultTable",
            "javax.faces.partial.execute":              "ocrForm:reportResultTable",
            "javax.faces.partial.render":               "ocrForm:reportResultTable",
            "javax.faces.behavior.event":               "page",
            "javax.faces.partial.event":                "page",
            "ocrForm:reportResultTable_pagination":     "true",
            "ocrForm:reportResultTable_first":          str(first_row),
            "ocrForm:reportResultTable_rows":           str(rows_per_page),
            "ocrForm:reportResultTable_skipChildren":   "true",
            "ocrForm:reportResultTable_encodeFeature":  "true",
            "ocrForm":                                  "ocrForm",
            "ocrForm:j_idt31_activeIndex":              tab_index,
            "ocrForm:reportResultTable_rppDD":          str(rows_per_page),
            "ocrForm:reportResultTable_rowExpansionState": "",
            "javax.faces.ViewState":                    viewstate,
        }

        time.sleep(delay)
        resp = session.post(
            post_url,
            files={k: (None, v) for k, v in payload.items()},
            timeout=60,
        )
        resp.raise_for_status()

        html = unwrap_jsf_response(resp.text, verbose=False)
        pages.append(html)

        page_records = len(parse_breach_table(html, verbose=False))
        print(f"\r  [{bar}] {pct:>3}%  page {page_num + 1}/{total_pages}  "
              f"rows {first_row + 1}–{row_end}  ({page_records} records)",
              end="", flush=True)

        new_vs = _extract_viewstate_from_jsf(resp.text)
        if new_vs:
            viewstate = new_vs

    print(f"\r  [{'█' * 20}] 100%  {total_pages}/{total_pages} pages — "
          f"{total:,} records fetched    ")

    return pages


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Scrape HIPAA breach data from the HHS OCR Breach Portal.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    p.add_argument("--tab", choices=["investigation", "archive"], default="investigation",
        help="Tab to scrape (default: investigation)")
    p.add_argument("--output", default="hhs_breaches",
        help="Output base filename without extension (default: hhs_breaches)")
    p.add_argument("--format", choices=["csv", "json", "excel"], default="csv",
        help="Output format (default: csv)")
    p.add_argument("--delay", type=float, default=2.0,
        help="Seconds between requests (default: 2.0)")
    p.add_argument("--file", default=None,
        help="Parse a locally downloaded CSV/Excel instead of scraping")
    p.add_argument("--summary", action="store_true",
        help="Print analytics summary after export")
    p.add_argument("--verbose", "-v", action="store_true",
        help="Print detailed progress")
    p.add_argument("--debug", action="store_true",
        help="Save raw HTTP responses to debug_*.txt files")
    p.add_argument("--all-pages", action="store_true",
        help="Fetch all pages, not just the first 100")
    p.add_argument("--from", dest="date_from", default=None, metavar="DATE",
        help="Start date inclusive (YYYY-MM-DD or MM/DD/YYYY)")
    p.add_argument("--to", dest="date_to", default=None, metavar="DATE",
        help="End date inclusive (YYYY-MM-DD or MM/DD/YYYY)")
    return p


def main():
    parser = build_parser()
    args = parser.parse_args()
    records = []

    # ── Mode 1: Parse a locally downloaded file ───────────────────────────
    if args.file:
        try:
            records = parse_local_file(args.file, verbose=args.verbose)
        except Exception as e:
            print(f"[✗] Failed to parse local file: {e}", file=sys.stderr)
            sys.exit(1)

    # ── Mode 2: Live scrape ───────────────────────────────────────────────
    else:
        session = make_session()

        try:
            _, viewstate, post_url, hidden_fields = fetch_initial_page(
                session, verbose=args.verbose, debug=args.debug
            )
        except Exception as e:
            print(f"[✗] Could not establish session: {e}", file=sys.stderr)
            print(MANUAL_INSTRUCTIONS)
            sys.exit(1)

        # Strategy A: initial GET contains investigation tab data
        init_html = ""
        records = []
        if args.tab == "investigation":
            if args.verbose:
                print("[i] Parsing breach table from initial page load...")
            try:
                init_resp = session.get(post_url, timeout=30)
                init_html = init_resp.text
                if args.debug:
                    Path("debug_initial_recheck.txt").write_text(init_html, encoding="utf-8")
                records = parse_breach_table(init_html, verbose=args.verbose)
                if records and args.verbose:
                    print(f"[✓] Got {len(records)} records from initial page")
            except Exception:
                records = []

        # Strategy B: AJAX tabChange POST (always for archive, fallback for investigation)
        if args.tab == "archive" or not records:
            try:
                tab_html, viewstate = fetch_tab_data(
                    session, tab=args.tab, viewstate=viewstate,
                    post_url=post_url, hidden_fields=hidden_fields,
                    delay=args.delay, verbose=args.verbose, debug=args.debug,
                )
            except Exception as e:
                print(f"[✗] Failed to retrieve tab data: {e}", file=sys.stderr)
                print(MANUAL_INSTRUCTIONS)
                sys.exit(1)
            records = parse_breach_table(tab_html, verbose=args.verbose)
            init_html = tab_html

        if not records:
            print("\n[!] No records found. Run with --debug --verbose for details.")
            print(MANUAL_INSTRUCTIONS)
            sys.exit(0)

        # ── Pagination ────────────────────────────────────────────────────
        if args.all_pages:
            total = _get_total_row_count(init_html)
            if total is None:
                print("[!] Could not read total record count — only first 100 saved.")
            elif total <= len(records):
                print(f"  All {total:,} records fit on one page.")
            else:
                all_pages = fetch_all_pages(
                    session, initial_html=init_html, viewstate=viewstate,
                    post_url=post_url,
                    tab_index="1" if args.tab == "archive" else "0",
                    delay=args.delay, verbose=args.verbose, known_total=total,
                )
                seen = {}
                for page_html in all_pages:
                    for rec in parse_breach_table(page_html, verbose=False):
                        key = (rec["name_of_covered_entity"],
                               rec["breach_submission_date"],
                               rec["individuals_affected"])
                        if key not in seen:
                            seen[key] = rec
                records = list(seen.values())
                if args.verbose:
                    print(f"[✓] Total after pagination: {len(records):,}")

    # ── Enrich ────────────────────────────────────────────────────────────
    records = enrich_records(records)

    # ── Date filter ───────────────────────────────────────────────────────
    if args.date_from or args.date_to:
        try:
            records = filter_by_date(records, date_from=args.date_from,
                                     date_to=args.date_to, verbose=args.verbose)
        except ValueError as e:
            print(f"[✗] Date filter error: {e}", file=sys.stderr)
            sys.exit(1)
        if not records:
            print("[!] No records remain after date filtering.")
            sys.exit(0)

    # ── Export ────────────────────────────────────────────────────────────
    output_file = export_records(records, output_path=args.output,
                                 fmt=args.format, verbose=args.verbose)
    print(f"✓ {len(records):,} breach records saved to: {output_file}")

    if args.summary:
        print_summary(records)


if __name__ == "__main__":
    main()
