"""
find_leads.py
=============
Finds businesses that (a) have NO website listed on Google, and (b) optionally
appear to have several branches under the same brand name.

Uses Google's Places API (New), with your own API key.

HOW TO USE
----------
1. Install dependencies:   pip install -r requirements.txt
2. Copy .env.example to .env and put your own Google Places API key in it.
   The key stays out of the script and out of git (.env is git-ignored).
3. In Google Cloud Console, enable "Places API (New)" for your project.
4. Edit the SEARCHES list below.
5. Run:   python find_leads.py
   No key yet? Try the built-in demo with invented businesses:   python find_leads.py --demo

Results are written to leads.csv and leads.xlsx (both git-ignored).

IMPORTANT: Google's Maps Platform terms limit how Places data may be stored and reused.
Read them before keeping or sharing results, and never publish the output files.
Contacting businesses is also covered by local privacy and marketing rules. Use this
for your own review only, and respect them.

COST NOTE
---------
Text Search (New) with these fields is billed per call (each page of up to 20 results is
one call). Check current pricing at https://mapsplatform.google.com/pricing/
"""

import argparse
import csv
import os
import time
import requests
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

# ============================================================
# CONFIG — edit this section
# ============================================================

# Loads GOOGLE_PLACES_API_KEY from your .env file (see .env.example)
load_dotenv()
API_KEY = os.getenv("GOOGLE_PLACES_API_KEY")

# Each entry is one search: a label naming the industry (used for the
# Industry column and for splitting leads into per-industry sheets), and
# the actual search query Google Places will run.
SEARCHES = [
    {"industry": "Gyms", "query": "gyms in Exampletown"},
    {"industry": "Salons", "query": "salons in Exampletown"},
    {"industry": "Diagnostic Labs", "query": "diagnostic labs in Exampletown"},
    # Add more here, e.g.:
    # {"industry": "Interior Designers", "query": "interior designers in Sampleville"},
]

# A business is flagged as "multi-branch" if this many locations share the
# same (normalized) brand name across ALL your searches combined.
# Set this to 1 to also see single-location businesses alongside multi-branch ones.
MIN_BRANCHES_TO_FLAG = 1

OUTPUT_FILE = "leads.csv"
OUTPUT_XLSX_FILE = "leads.xlsx"

# ============================================================
# Nothing below this line needs to be edited
# ============================================================

TEXT_SEARCH_URL = "https://places.googleapis.com/v1/places:searchText"

# Only ask for the fields we actually use — this keeps each call as cheap
# as possible under Google's field-based pricing.
FIELD_MASK = (
    "places.id,places.displayName,places.websiteUri,"
    "places.nationalPhoneNumber,places.formattedAddress,"
    "places.rating,places.userRatingCount,nextPageToken"
)

# Domain endings to try when double-checking a "no website" lead.
# Keep this short — each one is an extra network request per lead.
DOMAIN_GUESSES_TO_TRY = [".com", ".in", ".co.in"]


def text_search(query):
    """Runs a Places Text Search (New), following pagination, and returns
    a list of place dicts with the fields we asked for."""
    results = []
    headers = {
        "Content-Type": "application/json",
        "X-Goog-Api-Key": API_KEY,
        "X-Goog-FieldMask": FIELD_MASK,
    }
    body = {"textQuery": query, "pageSize": 20}

    while True:
        resp = requests.post(TEXT_SEARCH_URL, headers=headers, json=body)
        data = resp.json()

        if resp.status_code != 200:
            error_msg = data.get("error", {}).get("message", resp.text)
            print(f"  ! Search error for '{query}': {error_msg}")
            break

        results.extend(data.get("places", []))

        next_token = data.get("nextPageToken")
        if not next_token:
            break

        # Google requires a short delay before a next_page_token becomes valid.
        # Paging requests must repeat the original search parameters alongside
        # the pageToken, or Google rejects them with an "Empty text_query" error.
        time.sleep(2)
        body["pageToken"] = next_token

    return results


def normalize_name(name):
    """Rough normalization so 'Acme Fitness North' and
    'ACME FITNESS - South' are recognized as the same brand."""
    junk = ["best", "premium", "the", "gym", "salon", "institute",
            "coaching", "centre", "center", "diagnostics", "diagnostic",
            "lab", "labs", "clinic", "banquet", "hall", "unisex", "-", "|"]
    cleaned = name.lower()
    for word in junk:
        cleaned = cleaned.replace(word, "")
    return " ".join(cleaned.split())


def name_to_slug(name):
    """Turns a business name into a plausible domain slug, e.g.
    'Acme Fitness - North' -> 'acmefitness'.
    Returns None if the result isn't a sane, checkable domain slug (e.g. the
    Google listing name is really a marketing sentence, not a brand name)."""
    # Drop anything after a comma/dash/pipe — usually a branch name, not
    # part of the brand (e.g. "Sample Family Salon | Exampletown").
    core = name.split(",")[0].split("|")[0].split(" - ")[0]
    slug = "".join(ch for ch in core.lower() if ch.isalnum())
    # A real domain label can't exceed 63 characters — and in practice,
    # anything even close to that long is a descriptive Maps listing name,
    # not a real brand a business would register as a domain. Skip those
    # rather than guess at something that was never going to be a real URL.
    if not slug or len(slug) > 30:
        return None
    return slug


def check_domain_guesses(name):
    """Tries a few likely domains for a business name and returns the first
    one that responds, or None if none do (or if the name wasn't suitable
    for a domain guess at all). This is a real network check (not a
    search), so it directly confirms whether a domain exists — useful for
    catching cases where Google's website field is out of date."""
    slug = name_to_slug(name)
    if not slug:
        return None
    for ending in DOMAIN_GUESSES_TO_TRY:
        for prefix in ("https://www.", "https://"):
            url = f"{prefix}{slug}{ending}"
            try:
                resp = requests.head(url, timeout=4, allow_redirects=True)
                if resp.status_code < 400:
                    return url
            except Exception:
                # Any failure here (bad domain, timeout, connection refused,
                # DNS/label errors, etc.) just means "no site at this guess" —
                # never let one bad guess crash the whole run.
                continue
    return None


def sanitize_sheet_name(name):
    """Excel sheet names can't exceed 31 characters or contain
    : \\ / ? * [ ]  — strip/trim so each industry gets a valid tab name."""
    for ch in ':\\/?*[]':
        name = name.replace(ch, "")
    return name[:31] if name else "Leads"


def write_xlsx(leads, path):
    """Writes the leads to a formatted Excel workbook: one 'All Leads' sheet
    with everything, plus one additional sheet per industry. Phone numbers
    are stored as text (not numbers) so Excel doesn't strip leading zeros or
    the country code, which is a common way phone number columns get corrupted."""
    headers = ["Business Name", "Industry", "Branches (est.)",
               "Contact Number", "Address", "Rating", "Review Count"]

    def write_sheet(ws, sheet_leads):
        ws.append(headers)
        header_font = Font(bold=True)
        for col_num in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_num)
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        for lead in sheet_leads:
            row = [
                lead["name"],
                lead["industry"],
                lead["branch_count_estimate"],
                lead["phone"],
                lead["address"],
                lead["rating"],
                lead["review_count"],
            ]
            ws.append(row)
            # Force the phone number cell to be read as text, not a number —
            # otherwise Excel can strip a leading 0 or drop a country code.
            phone_cell = ws.cell(row=ws.max_row, column=4)
            phone_cell.number_format = "@"
            phone_cell.value = str(lead["phone"])

        ws.freeze_panes = "A2"

        # Auto-size columns roughly to their content, capped so addresses
        # don't stretch the sheet absurdly wide
        for col_num, header in enumerate(headers, 1):
            col_letter = get_column_letter(col_num)
            max_len = len(header)
            for row_num in range(2, ws.max_row + 1):
                val = ws.cell(row=row_num, column=col_num).value
                if val:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[col_letter].width = min(max_len + 2, 45)

    wb = Workbook()

    # First sheet: everything together
    all_sheet = wb.active
    all_sheet.title = "All Leads"
    write_sheet(all_sheet, leads)

    # One sheet per industry, in the order industries first appear
    seen_names = {"All Leads"}
    industries_in_order = []
    for lead in leads:
        if lead["industry"] not in industries_in_order:
            industries_in_order.append(lead["industry"])

    for industry in industries_in_order:
        industry_leads = [l for l in leads if l["industry"] == industry]
        sheet_name = sanitize_sheet_name(industry or "Uncategorized")
        # Guard against two different industry labels sanitizing to the
        # same 31-character sheet name
        base_name, suffix = sheet_name, 2
        while sheet_name in seen_names:
            sheet_name = sanitize_sheet_name(f"{base_name[:28]} {suffix}")
            suffix += 1
        seen_names.add(sheet_name)

        ws = wb.create_sheet(title=sheet_name)
        write_sheet(ws, industry_leads)

    wb.save(path)


# Invented businesses for --demo. Names, numbers and addresses are fictional.
DEMO_PLACES = [
    {"id": "demo1", "displayName": {"text": "Acme Fitness"}, "nationalPhoneNumber": "000-000-0001",
     "formattedAddress": "1 Sample Street, Exampletown", "rating": 4.6, "userRatingCount": 310, "_industry": "Gyms"},
    {"id": "demo2", "displayName": {"text": "Acme Fitness"}, "nationalPhoneNumber": "000-000-0002",
     "formattedAddress": "2 Sample Street, Exampletown", "rating": 4.4, "userRatingCount": 180, "_industry": "Gyms"},
    {"id": "demo3", "displayName": {"text": "Demo Glow Salon"}, "nationalPhoneNumber": "000-000-0003",
     "formattedAddress": "3 Sample Street, Exampletown", "rating": 4.8, "userRatingCount": 95, "_industry": "Salons"},
    {"id": "demo4", "displayName": {"text": "Example Diagnostics"}, "websiteUri": "https://example.com",
     "nationalPhoneNumber": "000-000-0004", "formattedAddress": "4 Sample Street, Exampletown",
     "rating": 4.1, "userRatingCount": 60, "_industry": "Diagnostic Labs"},
]


def collect_places(searches, demo=False):
    """Returns {place id: place dict}. In demo mode no network is used."""
    all_places = {}
    if demo:
        for place in DEMO_PLACES:
            place = dict(place)
            place["_normalized_name"] = normalize_name(place["displayName"]["text"])
            all_places[place["id"]] = place
        return all_places
    for search in searches:
        industry = search["industry"]
        query = search["query"]
        print(f"Searching: {query} ...")
        found = text_search(query)
        print(f"  found {len(found)} results")
        for place in found:
            place_id = place.get("id")
            if place_id:
                place["_normalized_name"] = normalize_name(place.get("displayName", {}).get("text", ""))
                # Keep the industry label from whichever search found the place first.
                if place_id not in all_places:
                    place["_industry"] = industry
                    all_places[place_id] = place
    return all_places


def select_candidates(places, min_branches):
    """Keeps businesses with NO website listed and at least `min_branches` same-brand locations."""
    branch_counts = {}
    for d in places:
        key = d["_normalized_name"]
        branch_counts[key] = branch_counts.get(key, 0) + 1
    candidates = []
    for d in places:
        has_website = bool(d.get("websiteUri"))
        branch_count = branch_counts.get(d["_normalized_name"], 1)
        if not has_website and branch_count >= min_branches:
            candidates.append({
                "name": d.get("displayName", {}).get("text", ""),
                "industry": d.get("_industry", ""),
                "branch_count_estimate": branch_count,
                "phone": d.get("nationalPhoneNumber", ""),
                "address": d.get("formattedAddress", ""),
                "rating": d.get("rating", ""),
                "review_count": d.get("userRatingCount", 0),
            })
    return candidates


def write_csv(leads, path):
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=[
            "name", "industry", "branch_count_estimate", "phone", "address", "rating", "review_count"])
        writer.writeheader()
        writer.writerows(leads)


def main(argv=None):
    parser = argparse.ArgumentParser(description="Find businesses with no website listed on Google.")
    parser.add_argument("--demo", action="store_true", help="use invented businesses; no API key or network needed")
    parser.add_argument("--skip-domain-check", action="store_true",
                        help="do not try guessed domains for each candidate (faster, fewer network requests)")
    args = parser.parse_args(argv)

    if not args.demo and not API_KEY:
        print("No API key found. Copy .env.example to .env and paste your "
              "Google Places API key into it, then run this again. "
              "Or try: python find_leads.py --demo")
        return

    all_places = collect_places(SEARCHES, demo=args.demo)
    print(f"\nTotal unique businesses found: {len(all_places)}")

    candidate_leads = select_candidates(list(all_places.values()), MIN_BRANCHES_TO_FLAG)

    leads, dropped_count = [], 0
    if args.demo or args.skip_domain_check:
        leads = candidate_leads
    else:
        print(f"\nDouble-checking {len(candidate_leads)} candidates for a real domain "
              "Google might have missed (this takes a bit longer)...")
        for i, lead in enumerate(candidate_leads, 1):
            if check_domain_guesses(lead["name"]):
                # A guessed domain responded: probably a site Google has not recorded. Drop it.
                dropped_count += 1
            else:
                leads.append(lead)
            if i % 10 == 0:
                print(f"  ...{i}/{len(candidate_leads)} double-checked")

    # Most reviews first: most real customer volume
    leads.sort(key=lambda x: x["review_count"] if isinstance(x["review_count"], int) else 0, reverse=True)

    write_csv(leads, OUTPUT_FILE)
    write_xlsx(leads, OUTPUT_XLSX_FILE)

    print(f"\nDone. {len(leads)} leads written to {OUTPUT_FILE} and {OUTPUT_XLSX_FILE}")
    if dropped_count:
        print(f"  ({dropped_count} candidates were dropped because a guessed domain responded)")
    print("Note: branch_count_estimate is based on name matching and can be noisy. "
          "Check each business on Google Maps before acting on it.")


if __name__ == "__main__":
    main()
