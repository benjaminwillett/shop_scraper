# Snowboard Shops Scraper

`snowboard_shops_scrape.py` collects snowboard shop listings from the Google Places API and writes them to an Excel workbook.

It supports:

- Google Places Text Search
- Google Places Nearby Search
- Place Details enrichment
- world-wide country sweeps using predefined country centers
- tiled nearby sweeps around each center for broader coverage
- dry-run mode for testing without API calls
- incremental Excel saves during scraping

## What It Does

The script builds a list of snowboard shops and enriches each result with:

- name
- formatted address
- city
- country
- state / region
- postcode
- phone number
- website

Email is included in the output schema, but Google Places generally does not provide it, so that field is normally blank.

## Requirements

- Python 3.x
- A valid Google Places API key
- Python packages:
  - `requests`
  - `openpyxl`
  - `python-dotenv`

If you are using this repo's encrypted environment loader, `.env.enc` is also supported through `env_loader.py`.

## Setup

Install dependencies if they are not already available in your environment:

```bash
pip install requests openpyxl python-dotenv
```

Set your Google API key in either:

- `.env`
- `.env.enc`
- the current shell environment

Minimum required variable:

```env
GOOGLE_API_KEY=your_google_places_api_key
```

## Environment Variables

The script is configured entirely through environment variables.

| Variable | Default | Purpose |
|---|---|---|
| `GOOGLE_API_KEY` | none | Required unless `DRY_RUN=1` |
| `LOG_LEVEL` | `INFO` | Logging level, e.g. `DEBUG` |
| `DRY_RUN` | `0` | When `1`, no live API calls are made |
| `TEST_COUNTRIES` | empty | Comma-separated ISO country list, e.g. `GB,IE,US` |
| `TEST_RINGS` | `0` | Overrides tile ring count when greater than 0 |
| `TEST_STEP_KM` | `0` | Overrides tile spacing when greater than 0 |
| `INCREMENTAL_SAVE` | `0` | When `1`, rows are appended to Excel as they are collected |
| `OUTPUT_FILENAME` | `snowboard_shops_data.xlsx` | Output workbook path |

## Default Execution Path

When run directly, the script executes:

```python
world_nearby_tiled_sweep(
    keyword="snowboard shop",
    radius=30000,
    step_km=50.0,
    rings=2,
    max_pages=3,
)
```

That means the default mode is:

1. Loop over a large built-in list of ISO countries
2. Resolve one or more center points for each country
3. Generate a hex-style tile pattern around each center
4. Run Google Places Nearby Search at each tile
5. De-duplicate results by `place_id`
6. Fetch Place Details for each unique result
7. Write the final rows to Excel

## Output

The workbook contains one sheet named `Snowboard Shops` with these columns:

| Column |
|---|
| Name |
| Address |
| City |
| Country |
| State |
| Postcode |
| Phone |
| Email |
| Website |

By default the output file is:

```text
snowboard_shops_data.xlsx
```

You can override it with:

```env
OUTPUT_FILENAME=output/snowboard_shops_au_nz.xlsx
```

## Usage

Run the script directly:

```bash
python snowboard_shops_scrape.py
```

### Example: dry run

```bash
set DRY_RUN=1
python snowboard_shops_scrape.py
```

### Example: test only Australia and New Zealand

```bash
set TEST_COUNTRIES=AU,NZ
set OUTPUT_FILENAME=au_nz_snowboard_shops.xlsx
python snowboard_shops_scrape.py
```

### Example: smaller tiled test scope

```bash
set TEST_COUNTRIES=GB
set TEST_RINGS=1
set TEST_STEP_KM=25
set LOG_LEVEL=DEBUG
python snowboard_shops_scrape.py
```

### PowerShell examples

```powershell
$env:TEST_COUNTRIES = "AU,NZ"
$env:OUTPUT_FILENAME = "au_nz_snowboard_shops.xlsx"
python .\snowboard_shops_scrape.py
```

```powershell
$env:DRY_RUN = "1"
python .\snowboard_shops_scrape.py
```

## Main Functions

### `place_details(place_id)`

Calls the Google Place Details endpoint and returns a richer record for a place.

### `text_search(...)`

Runs a Google Places Text Search query.

### `nearby_search(...)`

Runs a Google Places Nearby Search with retry handling for transient failures.

### `scrape_snowboard_shops(...)`

Runs Text Search pagination for a single query.

### `nearby_grid_scrape(...)`

Runs Nearby Search across a supplied list of centers.

### `world_nearby_sweep(...)`

Sweeps country centers without tiling.

### `world_nearby_tiled_sweep(...)`

The default execution mode. Builds tiles around each country center and searches each tile.

### `write_to_excel(rows, filename=...)`

Writes all collected rows to an Excel workbook.

### `append_row_to_excel(row, filename=...)`

Appends one row at a time when incremental saving is enabled.

## Coverage Model

This script does not do a true geographic world crawl. Coverage depends on:

- the built-in country list
- the availability of center points for each country
- the quality of Google Places results for the keyword `snowboard shop`
- the tile radius, tile spacing, and ring count

For countries not explicitly listed in `COUNTRY_CENTERS`, the script falls back to a capital-city coordinate when available.

## Logging

Logging is controlled by `LOG_LEVEL`.

Examples:

- `INFO`: high-level progress
- `DEBUG`: request URLs, statuses, paging, and per-result trace detail

Set it like this:

```env
LOG_LEVEL=DEBUG
```

## Notes and Caveats

### 1. API cost and rate limits

This script can generate a large number of Google Places API requests, especially in the default tiled world sweep mode. Use test scoping first.

Recommended first run:

```env
TEST_COUNTRIES=AU
TEST_RINGS=1
TEST_STEP_KM=25
```

### 2. Incremental save behavior

If `INCREMENTAL_SAVE=1`, rows are appended during scraping, and the script still performs a final batch write at the end. That means the final workbook can contain duplicate rows unless you clear the output file first or run with incremental saving disabled.

### 3. Existing output files are appended to

If `OUTPUT_FILENAME` already exists, the workbook is opened and new rows are appended. The script does not currently de-duplicate existing workbook contents.

### 4. Email is usually blank

The Places API rarely returns email addresses, so `Email` is present for schema consistency but is usually empty.

## Suggested Workflow

1. Start with `DRY_RUN=1` to confirm the script launches.
2. Run a single-country test with `TEST_COUNTRIES`.
3. Review the workbook output.
4. Increase rings or country scope only after confirming result quality and API usage.

## Example `.env`

```env
GOOGLE_API_KEY=your_google_places_api_key
LOG_LEVEL=INFO
DRY_RUN=0
INCREMENTAL_SAVE=0
OUTPUT_FILENAME=snowboard_shops_data.xlsx
TEST_COUNTRIES=AU,NZ
TEST_RINGS=1
TEST_STEP_KM=25
```
