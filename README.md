# Barchart Screenshot Tool

A Python tool to capture screenshots of the Barchart put-call ratios page using Playwright.

## Features

- Captures full-page screenshots of Barchart financial data pages
- Saves screenshots with timestamps for easy tracking
- Uses headless browser automation (no visible browser window)

## Prerequisites

- Python 3.10 or higher
- pip (Python package manager)

## Installation

1. Install the required Python packages:
   ```bash
   pip install -r requirements.txt
   ```

2. Install Playwright browsers:
   ```bash
   playwright install chromium
   ```

## Usage

Run the screenshot script:

```bash
python screenshot.py
```

Screenshots will be saved to the `screenshots/` directory with timestamps.

## Configuration

Settings live in a `.env` file next to `screenshot.py`, which is not committed. Copy the template and set your
own paths:

```powershell
Copy-Item .env.example .env
```


You can customize the screenshot by modifying the `take_screenshot()` function parameters:

- `url`: Change the target URL
- `output_dir`: Change the output directory
- `filename`: Specify a custom filename

## Daily view limit and blank pages

Barchart allows a limited number of free page views a day; after that it shows a
sign-up wall instead of the put-call page. The script now:

- counts page loads (and refreshes) per day and stops before `DAILY_VIEW_LIMIT`
  (default 20; set 0 to turn off, for example with a paid account)
- checks the window title and page text for the wall (`PAYWALL_CHECK`,
  `PAYWALL_PHRASES`) and stops the batch when it shows
- never saves a blank screenshot: a page still blank after `MAX_RETRIES` is
  reported as failed, and `MAX_CONSECUTIVE_BLANKS` blanks in a row stop the batch
- lists the symbols it didn't get to as "Not run" in the batch summary

## Tests

```bash
pip install pytest
python -m pytest tests
```

The tests fake the screen and Windows calls, so they run on any OS.

## Output

Screenshots are saved as PNG files in the `screenshots/` directory with the naming format:
`barchart_put_call_ratios_YYYYMMDD_HHMMSS.png`
