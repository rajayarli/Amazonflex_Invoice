from __future__ import annotations

from getpass import getpass
from pathlib import Path

from automation import DEFAULT_END_DATE, DEFAULT_START_DATE, scrape_invoices


def _prompt_non_empty(label: str, *, secret: bool = False) -> str:
    while True:
        value = getpass(label) if secret else input(label)
        value = value.strip()
        if value:
            return value
        print(f"{label.strip(': ')} is required.")


def main() -> None:
    excel_path = (Path.home() / "Amazon_Flex_Invoices.xlsx").resolve()
    csv_path = excel_path.with_suffix(".csv")

    print("Amazon Flex Invoice Scraper")
    print(f"Date range: {DEFAULT_START_DATE} to {DEFAULT_END_DATE}")
    print(f"Excel output: {excel_path}")
    print(f"CSV output: {csv_path}")
    print("")

    email = _prompt_non_empty("Amazon email: ")
    password = _prompt_non_empty("Amazon password: ", secret=True)

    print("")
    print("Starting scrape. Chrome will open.")
    print("Complete MFA if prompted and leave the Amazon tab open until export finishes.")
    print("")

    scrape_invoices(
        email=email,
        password=password,
        excel_path=str(excel_path),
        start_date=DEFAULT_START_DATE,
        end_date=DEFAULT_END_DATE,
        logger=print,
    )


if __name__ == "__main__":
    main()
