# Website-Gap-Finder

[![tests](https://github.com/Flash6000-dev/Website-Gap-Finder/actions/workflows/tests.yml/badge.svg)](https://github.com/Flash6000-dev/Website-Gap-Finder/actions/workflows/tests.yml)

A small Python command-line tool that finds **businesses with no website listed on Google**, and optionally those that look like
they have several branches under the same brand. It uses Google's official **Places API (New)** with your own API key. It doesn't
scrape web pages.

Useful for: a web designer or small agency sizing up a local market, or anyone studying how many local businesses have no web
presence.

## What it does

1. Runs each search you list (for example "gyms in Exampletown") through the Places Text Search API, following the result pages.
2. Keeps businesses that have **no website listed**.
3. Estimates branch counts by matching similar business names (it can be noisy, so check a lead on Google Maps before acting on it).
4. Optionally double-checks a few guessed domain names, in case Google's record is out of date.
5. Writes `leads.csv` and a formatted `leads.xlsx` (one sheet per industry), most-reviewed businesses first.

## Try it without a key

```sh
pip install -r requirements.txt
python find_leads.py --demo
```

`--demo` uses four invented businesses. It needs no API key and makes no network requests.

## Use it for real

1. Copy `.env.example` to `.env` and put your own Google Places API key in it (`.env` is git-ignored; never share it).
2. In Google Cloud Console, enable **Places API (New)** for your project. Billing must be enabled, and Google's free credit covers
   light use.
3. Edit the `SEARCHES` list near the top of `find_leads.py`.
4. Run `python find_leads.py`. Add `--skip-domain-check` to skip the guessed-domain step (faster, fewer requests).

## Please read before using the results

- **Google's terms.** The Google Maps Platform terms limit how Places data may be stored, cached and reused. Read them before you
  keep or share results. The output files are for your own review only and are git-ignored here. Do not publish them.
- **Privacy and marketing rules.** Business phone numbers and addresses are still personal data in some places. Local rules on data
  protection and unsolicited contact apply to you.
- **Accuracy.** Branch counts are a rough guess from names. Ratings and websites come from Google and may be out of date.

## Tests

```sh
pip install pytest
python -m pytest -q
```

## How it was built

I designed this and directed AI agents (Claude) to write the code and tests under my instructions. Commits carry `Co-Authored-By`
lines for that reason.

## Licence

MIT. See `LICENSE`.
