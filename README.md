# Amazon Flex Invoice Scraper

A local Amazon Flex scraper that downloads invoice summaries and details for the current Australian financial year and exports them to Excel and CSV.

## Features

- Automatically uses the current Australian financial year: `2025-07-01` to `2026-06-30`
- Launches Chrome and signs in to the Amazon Flex payments page
- Scrapes invoice summary rows and detailed modal rows
- Saves both:
  - `~/Amazon_Flex_Invoices.xlsx`
  - `~/Amazon_Flex_Invoices.csv`
- Includes a PySide6 GUI and a simpler terminal runner

## Installation

1. **Create and activate a virtual environment:**
   ```sh
   python3 -m venv .venv
   source .venv/bin/activate  # On Windows: .venv\Scripts\activate
   ```

2. **Install dependencies:**
   ```sh
   pip install -r requirements.txt
   ```

3. **Set up credentials (optional):**
   - The runner prompts for your Amazon Flex email and password.
   - Or create a `.env` file in the project root:
     ```
     AMAZON_EMAIL=your-email@example.com
     AMAZON_PASSWORD=your-password
     ```

## Usage

Run the terminal scraper:
```sh
python run_scraper.py
```

Or run the GUI:
```sh
python main.py
```

The scraper opens Chrome, completes login, sets the date range automatically, scrapes the invoices, and writes the export files to your home folder.

## Packaging as a Standalone App

To build the desktop app bundle:

```sh
pyinstaller "Amazon Flex Invoice Scraper.spec"
```

## Troubleshooting

- If ChromeDriver startup hangs, make sure Google Chrome is installed and up to date.
- Ensure Chrome is installed and up to date.
- Leave the Amazon tab open until export finishes.

## Disclaimer

This tool is for personal use only. Scraping websites may violate their terms of service. Use responsibly and at your own risk.
