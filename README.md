# URL Crawler

A CLI tool that crawls a list of URLs, extracts SEO/content metadata, and exports the results to a timestamped Excel file.

## Extracted fields

| Field | Description |
|---|---|
| `url` | Original URL |
| `domain_type` | TLD of the domain (`.com`, `.edu`, `.org`, …) |
| `h2_count` | Number of `<h2>` tags in the page body |
| `h3_count` | Number of `<h3>` tags in the page body |
| `last_updated` | Date detected from JSON-LD, `<meta>`, `<time>`, or visible text |
| `author_schema_present` | `1` if JSON-LD contains an `"author"` field |
| `medical_credentials_detected` | `1` if the page contains MD, DO, RN, PhD, PharmD, NP, PA, or MBBS |
| `organization_schema_present` | `1` if JSON-LD contains an `"Organization"` type |
| `li_count` | Number of `<li>` elements in the page body |
| `status` | HTTP status code, or an error message |

## Requirements

- Python 3.10 or later
- pip

## Installation

```bash
# 1. (Recommended) create and activate a virtual environment
python -m venv .venv

# Windows
.venv\Scripts\activate

# macOS / Linux
source .venv/bin/activate

# 2. Install dependencies
pip install -r requirements.txt
```

## Usage

### Interactive mode — paste URLs directly

```bash
python crawler.py
```

You will be prompted to paste URLs one per line. Press **Enter** on a blank line (or send EOF with `Ctrl+D` on macOS/Linux or `Ctrl+Z` on Windows) to start the crawl.

### File mode — read URLs from a text file

```bash
python crawler.py urls.txt
```

`urls.txt` should contain one URL per line:

```
https://example.com
https://another-site.org/page
```

## Output

- A live table is printed in the terminal as each URL is processed.
- When all URLs are done, an Excel file named `crawl_results_YYYYMMDD_HHMMSS.xlsx` is saved in the current directory.

## Anti-blocking behaviour

- Rotates User-Agent headers via `fake-useragent`.
- Adds a random 1–3 second delay between requests.
- Retries up to 3 times with exponential backoff on transient errors.
- Falls back to `cloudscraper` automatically on 403/429 responses.
- Falls back to unverified SSL requests (with a warning) on SSL errors.
