# Google Maps Business Lead Scraper

A command-line Python tool that discovers Google Maps business listings, extracts structured business data, and exports the results to Excel workbooks. It is designed for lead research workflows where the user provides one or more search queries before launching the program.

The scraper runs in three stages:

1. **Discovery**: opens Google Maps in Chrome through Selenium and scrolls the results feed to collect unique listing candidates.
2. **Listing extraction**: opens or refinds each listing and extracts business details such as name, category, address, phone, website, rating, review count, and Google Maps URL.
3. **Email enrichment**: crawls each discovered business website and attempts to find a primary email address from the homepage or likely contact/about pages.

Generated Excel files include a clean `Businesses` sheet for lead workflows and a `Raw Data` sheet with additional diagnostic fields.

## Features

- CLI-only configuration with no source-code editing required.
- Supports one query, repeated query flags, or a text file of queries.
- Exports formatted `.xlsx` workbooks.
- Deduplicates listings across queries.
- Saves discovery checkpoints during long runs.
- Optional standalone email enrichment for an existing workbook.
- Uses Selenium Manager, so a manually downloaded ChromeDriver is usually not required.

## Requirements

- Python 3.10 or newer.
- Google Chrome or Google Chrome Stable available on `PATH`.
- Internet access.
- Python packages from `requirements.txt`.

The most tested runtime is Ubuntu 24.04 on WSL with Chrome Stable. Native Linux should also work when Chrome and the required shared libraries are installed. Windows can work if Python, Chrome, and Selenium can launch a local Chrome session correctly, but the included setup script is WSL-focused.

## Installation

Clone the repository, then install dependencies:

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

On Ubuntu 24.04 or WSL Ubuntu 24.04, you can use the setup script:

```bash
bash scripts/setup_wsl_ubuntu_24_04.sh
source .venv/bin/activate
```

## Basic Usage

Run a small scrape:

```bash
python main.py --query "restaurants in Milan" --max-results 25 --discovery-target 50
```

Run multiple queries in one batch:

```bash
python main.py \
  --query "restaurants in Milan" \
  --query "cafes in Rome" \
  --max-results 100 \
  --discovery-target 250 \
  --max-workers 3
```

Use a query file:

```bash
python main.py --queries-file queries.txt --max-results 100 --discovery-target 250
```

Example `queries.txt`:

```text
# one query per line
restaurants in Milan
cafes in Rome
dentists in Turin
```

## CLI Options

`main.py` accepts:

- `--query "search text"`: Google Maps search query. Repeat for multiple queries.
- `--queries-file path/to/queries.txt`: text file with one query per line. Lines beginning with `#` are ignored.
- `--output-dir path/to/results`: directory where run folders, checkpoints, and workbooks are saved. Defaults to `./results`.
- `--max-workers N`: number of parallel browser workers used during listing extraction. Default is `3`.
- `--max-results N`: maximum number of discovered listings to process in phase 2. Use `0` or a negative value for no cap.
- `--discovery-target N`: target number of listings to discover before phase 2. Use `0` or a negative value for no cap.
- `--country-prefix "+39"`: optional phone prefix used when normalizing extracted phone numbers.

At least one `--query` or `--queries-file` must be provided.

## Output

Each run creates a timestamped folder inside `results` or the directory passed through `--output-dir`.

Typical files:

- `<query>_<date>_phase1_checkpoint.json`: discovery checkpoint and diagnostics.
- `<query>_<date>.xlsx`: workbook for an individual query.
- `<query>_<date>_combined.xlsx`: deduplicated workbook across all queries in the batch.
- `<query>_<date>_with_emails.xlsx`: workbook after email enrichment.

The workbook has two sheets:

- `Businesses`: clean lead list with category, company name, address, city, website, phone, email, and contact page.
- `Raw Data`: fuller extraction output and status fields for debugging.

## Standalone Email Enrichment

If you already have a workbook from the scraper and want to rerun only the website email crawl:

```bash
python phase3_email_enrichment.py results/run_folder/example_combined.xlsx --max-workers 8
```

The script writes a new workbook next to the input file with `_with_emails` appended to the filename.

## Testing

Run the included unit tests:

```bash
python -m unittest discover -s tests
```

The tests cover query selection, discovery checkpoint parsing, email extraction, workbook export behavior, and the standalone enrichment flow.

## Notes

- Google Maps pages change frequently, so selector maintenance may be needed over time.
- Scraping can be affected by network speed, account state, consent screens, and local Chrome behavior.
- Use this tool responsibly and follow the terms, robots policies, rate limits, and legal requirements that apply to your use case and jurisdiction.

## Screenshots

Example CLI run:

![CLI run example](docs/screenshots/cli-run-example.png)

Formatted Excel lead list:

![Businesses sheet output](docs/screenshots/businesses-sheet.png)

Raw extraction and email enrichment data:

![Raw data sheet output](docs/screenshots/raw-data-sheet.png)
