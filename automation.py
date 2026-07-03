"""
automation.py
~~~~~~~~~~~~~

Core Selenium automation for Amazon Flex invoice scraping.

This version is GUI-only (no FastAPI). It exports a single Excel sheet:
- Top: all detail rows (Date, Invoice #, Type, Description, Amount)
- Then: analytics blocks (per-invoice totals, monthly, weekly (friendly labels), yearly)

Usage from GUI:
    from automation import scrape_invoices
    scrape_invoices(email, password, excel_path, use_profile, profile_path, headless)
"""

from __future__ import annotations

import os
import re
import time
import shutil
from pathlib import Path
from typing import Callable, Optional

import pandas as pd
from typing import Any
try:
    from dotenv import load_dotenv
except Exception:  # fallback if dotenv not installed at edit time
    def load_dotenv(*args: Any, **kwargs: Any) -> None:
        return None

# Optional driver management (keeps runtime flexible in dev/frozen app)
try:
    from webdriver_manager.chrome import ChromeDriverManager
except Exception:
    ChromeDriverManager = None  # type: ignore[assignment]

# --------- Lazy selenium import helper, so module import doesn't fail if Selenium isn't installed yet ----------
def _lazy_import_selenium():
    global webdriver, Options, By, WebDriverWait, EC, ChromeService
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.chrome.service import Service as ChromeService
    return webdriver, Options, By, WebDriverWait, EC, ChromeService
# --------------------------------------------------------------------------------------------------------------

DEFAULT_START_DATE = "2025-07-01"
DEFAULT_END_DATE = "2026-06-30"
DEFAULT_CHROME_BINARY = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
DEFAULT_CHROMEDRIVER = str(
    (
        Path.home()
        / ".wdm/drivers/chromedriver/mac64/149.0.7827.155/chromedriver-mac-arm64/chromedriver"
    ).resolve()
)


def _load_credentials() -> tuple[str, str]:
    """
    Load email/password from environment (.env supported).
    Used only when scrape_invoices() isn't supplying credentials directly.
    """
    load_dotenv()
    email = os.getenv("AMAZON_EMAIL")
    password = os.getenv("AMAZON_PASSWORD")
    if not email or not password:
        raise ValueError(
            "Missing credentials. Set AMAZON_EMAIL and AMAZON_PASSWORD in environment or pass via GUI."
        )
    return email, password


def _resolve_chrome_binary() -> str:
    binary_candidates = [
        os.getenv("GOOGLE_CHROME_BIN"),
        DEFAULT_CHROME_BINARY,
        shutil.which("google-chrome"),
        shutil.which("chrome"),
    ]
    for candidate in binary_candidates:
        if candidate and Path(candidate).exists():
            return str(Path(candidate).resolve())
    raise FileNotFoundError("Google Chrome binary was not found.")


def _resolve_chromedriver_path() -> Optional[str]:
    candidate_paths = [
        os.getenv("CHROMEDRIVER"),
        DEFAULT_CHROMEDRIVER,
        shutil.which("chromedriver"),
    ]
    for candidate in candidate_paths:
        if candidate and Path(candidate).exists():
            return str(Path(candidate).resolve())
    return None


def run_scrape(
    *,
    use_profile: bool = False,
    profile_path: Optional[str] = None,
    headless: bool = False,
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    logger: Optional[Callable[[str], None]] = None,
) -> tuple[list[dict], list[dict]]:
    """
    Scrape Amazon Flex invoices.

    Returns
    -------
    (final_invoice_summary, invoice_details)
    - final_invoice_summary: list of dicts with keys like Date, Biller, Invoice ID, Amount
    - invoice_details: list of dicts with keys: Invoice #, Type, Description, Amount (numeric string before currency)
    """
    def log(message: str) -> None:
        if logger is not None:
            try:
                logger(message)
            except Exception:
                print(message)
        else:
            print(message)

    # Credentials from environment (set by scrape_invoices())
    email, password = _load_credentials()
    log("Loaded credentials.")

    # Selenium (lazy import)
    webdriver, Options, By, WebDriverWait, EC, ChromeService = _lazy_import_selenium()
    from selenium.common.exceptions import TimeoutException

    # Chrome options
    chrome_opts = Options()
    chrome_opts.add_argument("--start-maximized")
    chrome_binary = _resolve_chrome_binary()
    chrome_opts.binary_location = chrome_binary
    log(f"Using Chrome binary: {chrome_binary}")
    if headless:
        chrome_opts.add_argument("--headless=new")

    if use_profile and profile_path:
        abs_profile_path = str(Path(profile_path).expanduser().resolve())
        chrome_opts.add_argument(f"--user-data-dir={abs_profile_path}")
        log(f"Using Chrome profile: {abs_profile_path}")

    # Start driver (prefer webdriver-manager to match installed Chrome; fallback to Selenium Manager)
    def _ensure_browser_window(context: str) -> None:
        try:
            handles = driver.window_handles
        except Exception as exc:
            raise RuntimeError(f"Chrome window is unavailable while {context}.") from exc
        if not handles:
            raise RuntimeError(f"Chrome window was closed while {context}.")

    def _click_element(element: Any) -> None:
        try:
            element.click()
        except Exception:
            driver.execute_script("arguments[0].click();", element)

    def _close_invoice_modal() -> None:
        close_btn = wait.until(
            EC.element_to_be_clickable((By.XPATH, "//button[contains(@class, 'af-modal-close')]"))
        )
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", close_btn)
        _click_element(close_btn)
        wait.until(EC.invisibility_of_element_located((By.CLASS_NAME, "af-modal-title-container")))

    chromedriver_path = _resolve_chromedriver_path()
    if chromedriver_path:
        log(f"Using ChromeDriver: {chromedriver_path}")
        service = ChromeService(chromedriver_path)
    else:
        log("ChromeDriver binary not found locally. Falling back to Selenium Manager.")
        try:
            if ChromeDriverManager is not None:
                service = ChromeService(ChromeDriverManager().install())
            else:
                service = ChromeService()  # type: ignore[call-arg]
        except Exception:
            service = ChromeService()  # type: ignore[call-arg]

    log("Launching ChromeDriver…")
    driver = webdriver.Chrome(service=service, options=chrome_opts)
    log("Chrome launched.")
    wait = WebDriverWait(driver, 30)

    final_invoice_summary: list[dict] = []
    invoice_details: list[dict] = []

    try:
        # Go to invoices page
        log("Navigating to Amazon Flex payments page…")
        driver.get("https://logistics.amazon.com.au/flexpayments/simpson/invoices/flex")

        # Login flow
        log("Waiting for login page…")
        email_input = wait.until(EC.presence_of_element_located((By.ID, "ap_email")))
        email_input.send_keys(email)
        driver.find_element(By.ID, "continue").click()

        pwd_input = wait.until(EC.presence_of_element_located((By.ID, "ap_password")))
        pwd_input.send_keys(password)
        driver.find_element(By.ID, "signInSubmit").click()
        log("Submitted login form. Complete MFA if prompted.")

        # Wait for search inputs (user must manually set date range & click Search)
        start_input = wait.until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "#app > main > div > div.af-column > div:nth-child(2) > div:nth-child(1) > input[type='date']")
            )
        )
        end_input = wait.until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "#app > main > div > div.af-column > div:nth-child(2) > div:nth-child(2) > input[type='date']")
            )
        )
        # Choose date range (use GUI-provided if available, else defaults)
        sd = start_date or DEFAULT_START_DATE
        ed = end_date or DEFAULT_END_DATE

        def _parse_iso(dstr: str, fallback: str):
            try:
                y, m, d = dstr.split("-")
                return int(y), int(m), int(d)
            except Exception:
                fy, fm, fd = fallback.split("-")
                return int(fy), int(fm), int(fd)

        sy, sm, sd_day = _parse_iso(sd, DEFAULT_START_DATE)
        ey, em, ed_day = _parse_iso(ed, DEFAULT_END_DATE)

        # Set date range automatically (native setter + events + verify + retry)
        def _set_date_with_events(el, y, m, d):
            date_str = f"{y:04d}-{m:02d}-{d:02d}"
            driver.execute_script(
                """
                const [el, val] = arguments;
                const proto = Object.getPrototypeOf(el);
                const desc = Object.getOwnPropertyDescriptor(proto, 'value');
                if (desc && desc.set) {
                    desc.set.call(el, val);
                } else {
                    el.value = val;
                }
                el.dispatchEvent(new Event('input', {bubbles: true}));
                el.dispatchEvent(new Event('change', {bubbles: true}));
                """,
                el, date_str
            )
            return date_str

        try:
            target_start = _set_date_with_events(start_input, sy, sm, sd_day)
            target_end   = _set_date_with_events(end_input,   ey, em, ed_day)

            # Verify and retry if page logic overwrites values
            for attempt in range(3):
                s_val = start_input.get_attribute("value")
                e_val = end_input.get_attribute("value")
                if s_val == target_start and e_val == target_end:
                    break
                time.sleep(0.5)
                target_start = _set_date_with_events(start_input, sy, sm, sd_day)
                target_end   = _set_date_with_events(end_input,   ey, em, ed_day)

            log(f"Set date range: {sd} to {ed}")

            # Try to auto-click the Search button so the page persists the values
            try:
                search_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(., 'Search invoices') or contains(., 'Search')]")))
                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", search_btn)
                time.sleep(0.2)
                search_btn.click()
                log("Clicked 'Search invoices'.")
            except Exception as se:
                log(f"Could not click Search automatically: {se}")

        except Exception as e:
            log(f"Could not set default date range: {e}")

        # Wait for results table to load at least one row
        previous_row_count = 0
        for _ in range(90):
            rows = driver.find_elements(By.XPATH, "//table/tbody/tr")
            if len(rows) > 0 and len(rows) != previous_row_count:
                break
            previous_row_count = len(rows)
            time.sleep(1)

        log(f"Detected {len(rows)} invoice rows. Beginning scrape…")

        # Re-read date values (from the page) for logging
        start_input = wait.until(EC.presence_of_element_located((By.XPATH, "//*[@id='app']/main/div/div[1]/div[2]/div[1]/input")))
        end_input   = wait.until(EC.presence_of_element_located((By.XPATH, "//*[@id='app']/main/div/div[1]/div[2]/div[2]/input")))
        start_str = start_input.get_attribute("value")
        end_str   = end_input.get_attribute("value")
        log(f"Date range in page: {start_str} to {end_str}")

        # Try to set rows per page to 3000 to minimize paging
        try:
            dropdown = wait.until(EC.element_to_be_clickable((By.XPATH, "//*[@id='app']/main/div/div[1]/div[3]/div[1]/div")))
            driver.execute_script("arguments[0].scrollIntoView(true);", dropdown)
            dropdown.click()
            time.sleep(1)
            option_3000 = wait.until(EC.element_to_be_clickable((By.XPATH, "//ul[@role='listbox']/li[text()='3000']")))
            driver.execute_script("arguments[0].scrollIntoView(true);", option_3000)
            option_3000.click()
            log("Adjusted records per page to 3000.")
            time.sleep(2)
        except Exception as e:
            log(f"Could not set records per page (continuing). Error: {e}")

        # Scrape summary table
        invoice_summary: list[dict[str, str]] = []
        rows = driver.find_elements(By.XPATH, "//table/tbody/tr")
        log(f"Found {len(rows)} summary rows.")
        for row in rows:
            cols = row.find_elements(By.TAG_NAME, "td")
            if len(cols) >= 3:
                invoice_summary.append(
                    {
                        "Date": cols[0].text.strip(),
                        "Biller": cols[1].text.strip(),
                        "Invoice ID": cols[2].text.strip(),
                    }
                )

        # Scrape each modal's details
        view_buttons = driver.find_elements(By.XPATH, "//button[contains(text(), 'View')]")
        log(f"Processing {len(view_buttons)} invoice detail modals…")

        for i, summary_row in enumerate(invoice_summary):
            invoice_id = summary_row["Invoice ID"]
            last_error: Optional[Exception] = None

            for attempt in range(2):
                try:
                    _ensure_browser_window(f"processing invoice {invoice_id}")

                    table_rows = driver.find_elements(By.XPATH, "//table/tbody/tr")
                    if i >= len(table_rows):
                        raise RuntimeError(
                            f"Expected summary row {i + 1} for invoice {invoice_id}, but only found {len(table_rows)} rows."
                        )

                    cols = table_rows[i].find_elements(By.TAG_NAME, "td")
                    if len(cols) < 4:
                        raise RuntimeError(
                            f"Could not find the View button cell for invoice {invoice_id} on row {i + 1}."
                        )

                    view_btn_candidates = cols[-1].find_elements(By.XPATH, ".//button[contains(., 'View')]")
                    if not view_btn_candidates:
                        raise RuntimeError(f"Could not find a View button for invoice {invoice_id}.")

                    button = view_btn_candidates[0]
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", button)
                    time.sleep(0.4)
                    _click_element(button)

                    wait.until(EC.visibility_of_element_located((By.CLASS_NAME, "af-modal-title-container")))
                    detail_rows = wait.until(
                        EC.presence_of_all_elements_located(
                            (By.XPATH, "//table[contains(@class, 'simpson-invoice-details-modal-tables')]//tr")
                        )
                    )

                    extracted_amount = ""
                    detail_records: list[dict[str, str]] = []

                    for drow in detail_rows:
                        cols = drow.find_elements(By.TAG_NAME, "td")
                        if len(cols) != 3:
                            continue

                        row_type = cols[0].text.strip()
                        desc = cols[1].text.strip()
                        amount_txt = cols[2].text.strip()
                        numeric_amount = amount_txt.split(" ")[0] if amount_txt else ""
                        detail_records.append(
                            {
                                "Invoice #": invoice_id,
                                "Type": row_type,
                                "Description": desc,
                                "Amount": numeric_amount,
                            }
                        )
                        if "original invoice" in row_type.lower():
                            extracted_amount = amount_txt

                    if not detail_records:
                        raise RuntimeError(f"No detail rows were captured for invoice {invoice_id}.")

                    invoice_details.extend(detail_records)

                    summary = dict(summary_row)
                    summary["Amount"] = extracted_amount.split(" ")[0] if extracted_amount else ""
                    final_invoice_summary.append(summary)

                    _close_invoice_modal()
                    time.sleep(0.3)
                    log(f"Processed invoice {i+1}/{len(invoice_summary)}: {invoice_id}")
                    break
                except Exception as exc:
                    last_error = exc
                    error_text = str(exc)
                    if "no such window" in error_text.lower() or "web view not found" in error_text.lower():
                        raise RuntimeError(
                            f"Chrome window closed while scraping invoice {invoice_id}. "
                            "Leave the Amazon tab open until the export finishes."
                        ) from exc

                    log(
                        f"Retrying invoice {invoice_id} after scrape error "
                        f"(attempt {attempt + 1}/2): {exc}"
                    )
                    try:
                        _ensure_browser_window(f"recovering invoice {invoice_id}")
                        _close_invoice_modal()
                        time.sleep(0.3)
                    except TimeoutException:
                        pass
            else:
                raise RuntimeError(
                    f"Failed to scrape invoice {invoice_id} after 2 attempts."
                ) from last_error

        return final_invoice_summary, invoice_details

    finally:
        try:
            driver.quit()
        except Exception:
            pass
        log("Browser closed.")


def _to_number(val):
    # import numpy as np  # unused
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return pd.NA
    s = str(val).strip()
    s = s.replace(",", "")
    s = re.sub(r"[^\d\.\-\(\)]", "", s)  # keep digits/dot/minus/parens
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        return float(s)
    except Exception:
        return pd.NA


def write_one_sheet_with_analytics(
    *,
    final_invoice_summary: list[dict],
    invoice_details: list[dict],
    out_path: str = "Amazon_Flex_Invoices.xlsx",
    logger: Optional[Callable[[str], None]] = None,
) -> None:
    def log(m: str): print(m) if logger is None else logger(m)

    import calendar

    def ordinal(n: int) -> str:
        return "%d%s" % (
            n,
            "th" if 11 <= (n % 100) <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th"),
        )

    output_path = Path(out_path).expanduser().resolve()
    csv_path = output_path.with_suffix(".csv")

    log("Preparing export data…")

    details_df = pd.DataFrame(invoice_details)
    summary_df = pd.DataFrame(final_invoice_summary)

    # Map Date from summary -> details (by Invoice #/Invoice ID)
    date_map = {}
    if not summary_df.empty and "Invoice ID" in summary_df.columns:
        date_map = dict(zip(summary_df["Invoice ID"], summary_df.get("Date", "")))
    if "Invoice #" in details_df.columns:
        details_df["Date"] = details_df["Invoice #"].map(date_map).fillna("")

    # Amount to numeric
    details_df["Amount"] = details_df.get("Amount", pd.Series(dtype=float)).apply(_to_number)

    # ---- Clean up noisy/duplicate rows from modal table ----
    for _col in ["Type", "Description", "Invoice #"]:
        if _col in details_df.columns:
            details_df[_col] = details_df[_col].astype(str).str.strip()

    def _is_empty_val(v):
        return (pd.isna(v) or str(v).strip() == "")

    if set(["Type", "Description", "Amount"]).issubset(details_df.columns):
        blank_mask = details_df[["Type", "Description", "Amount"]].apply(
            lambda r: all(_is_empty_val(x) for x in r), axis=1
        )
        details_df = details_df[~blank_mask].copy()

    # Drop exact duplicates across key fields
    subset_cols = [c for c in ["Invoice #", "Type", "Description", "Amount", "Date"] if c in details_df.columns]
    if subset_cols:
        details_df = details_df.drop_duplicates(subset=subset_cols, keep="first")  # type: ignore[arg-type]

    # Parse date & derive periods + friendly week label
    parsed = pd.to_datetime(details_df.get("Date", ""), errors="coerce", dayfirst=True)
    details_df["DateParsed"] = parsed
    details_df["Year"] = details_df["DateParsed"].dt.year
    details_df["Month"] = details_df["DateParsed"].dt.to_period("M").astype(str)

    # Week of month: 1..5 and label like "Aug 1st week 2025"
    d = details_df["DateParsed"]
    week_of_month = ((d.dt.day - 1) // 7 + 1).astype("Int64")
    # Safely derive month abbreviation (handle NaN and float months)
    month_series = d.dt.month  # may be float/Int64 with NA
    month_abbr = month_series.apply(
        lambda m: calendar.month_abbr[int(m)] if pd.notna(m) else ""
    )
    year_str = details_df["Year"].astype("Int64").astype(str)
    wom_str = week_of_month.apply(lambda w: ordinal(int(w)) if pd.notna(w) else "")
    details_df["WeekLabel"] = month_abbr + " " + wom_str + " week " + year_str

    # ---------- aggregations ----------
    per_invoice = (
        details_df.groupby("Invoice #", dropna=False, as_index=False)["Amount"]
        .sum()
        .rename(columns={"Amount": "Invoice_Total"})
        .sort_values("Invoice_Total", ascending=False)
    )
    monthly = (
        details_df.dropna(subset=["DateParsed"])  # type: ignore[arg-type]
        .groupby("Month", dropna=False, as_index=False)["Amount"]
        .sum()
        .rename(columns={"Amount": "Monthly_Total"})  # type: ignore[arg-type]
        .sort_values("Month")
    )
    weekly = (
        details_df.dropna(subset=["DateParsed"])  # type: ignore[arg-type]
        .groupby("WeekLabel", dropna=False, as_index=False)["Amount"]
        .sum()
        .rename(columns={"Amount": "Weekly_Total"})  # type: ignore[arg-type]
        .sort_values("WeekLabel")
    )
    yearly = (
        details_df.dropna(subset=["DateParsed"])  # type: ignore[arg-type]
        .groupby("Year", dropna=False, as_index=False)["Amount"]
        .sum()
        .rename(columns={"Amount": "Yearly_Total"})  # type: ignore[arg-type]
        .sort_values("Year")
    )

    # Curate datasets for readability
    # Monthly: last 12 months in chronological order
    monthly_plot = monthly.copy()
    try:
        monthly_plot["MonthDate"] = pd.PeriodIndex(monthly_plot["Month"], freq="M").to_timestamp()
        monthly_plot = monthly_plot.sort_values("MonthDate").tail(12)
        monthly_plot = monthly_plot.drop(columns=["MonthDate"], errors="ignore")
    except Exception:
        monthly_plot = monthly

    # Weekly: order by earliest date seen for that label, show last 10
    week_order = (details_df.dropna(subset=["DateParsed"])  # type: ignore[arg-type]
                   .groupby("WeekLabel", dropna=False)["DateParsed"].min()
                   .reset_index().rename(columns={"DateParsed": "WeekStart"}))  # type: ignore[arg-type]
    weekly_plot = weekly.merge(week_order, on="WeekLabel", how="left")
    weekly_plot = weekly_plot.sort_values("WeekStart").tail(10).drop(columns=["WeekStart"], errors="ignore")

    # Yearly: keep as-is (typically few categories)
    yearly_plot = yearly.copy()

    # Top invoices: top 10
    per_invoice_top = per_invoice.head(10).copy()

    # reorder details columns nicely
    preferred = ["Date", "DateParsed", "Invoice #", "Type", "Description", "Amount", "Year", "Month", "WeekLabel"]
    cols = [c for c in preferred if c in details_df.columns] + [c for c in details_df.columns if c not in preferred]
    details_df = details_df[cols]

    csv_df = details_df.copy()
    if "DateParsed" in csv_df.columns:
        csv_df["DateParsed"] = csv_df["DateParsed"].dt.strftime("%Y-%m-%d").fillna("")
    csv_df.to_csv(csv_path, index=False)
    log(f"CSV saved to: {csv_path}")

    log("Preparing Excel workbook…")
    import xlsxwriter.utility as xl

    # ---------- write workbook ----------
    log(f"Saving invoices to {output_path}…")
    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        sheet = "Invoices_Detail"
        details_df.to_excel(writer, index=False, sheet_name=sheet)
        ws: Any = writer.sheets[sheet]
        wb: Any = writer.book

        # formats
        fmt_header = wb.add_format({"bold": True})
        fmt_num    = wb.add_format({"num_format": "#,##0.00"})
        fmt_date   = wb.add_format({"num_format": "yyyy-mm-dd"})

        # freeze & filter
        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, max(0, len(details_df)), max(0, len(details_df.columns) - 1))

        # autosize & column formats
        for idx, col in enumerate(details_df.columns):
            sample = details_df[col].astype(str).head(1000)
            max_len = max([len(str(col))] + [len(x) for x in sample])
            ws.set_column(idx, idx, min(max_len + 2, 50))
            if col.lower() == "amount":
                ws.set_column(idx, idx, None, fmt_num)
            if col.lower() == "dateparsed":
                ws.set_column(idx, idx, None, fmt_date)

        # total row under details
        if "Amount" in details_df.columns and len(details_df) > 0:
            total_row = len(details_df) + 1
            amt_col_idx = details_df.columns.get_loc("Amount")
            col_letter = xl.xl_col_to_name(amt_col_idx)
            first_data_row = 2
            last_data_row = len(details_df) + 1
            ws.write(total_row, max(0, min(1, len(details_df.columns)-1)), "Total", fmt_header)
            ws.write_formula(total_row, amt_col_idx,
                             f"=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})",
                             fmt_num)

        # ====== hidden data sheet for charts ======
        data_sheet = "AnalyticsData"
        monthly_plot.to_excel(writer, index=False, sheet_name=data_sheet, startrow=0, startcol=0)
        weekly_plot.to_excel(writer,  index=False, sheet_name=data_sheet, startrow=0, startcol=4)
        yearly_plot.to_excel(writer,  index=False, sheet_name=data_sheet, startrow=0, startcol=8)
        per_invoice_top.to_excel(writer, index=False, sheet_name=data_sheet, startrow=0, startcol=12)

        wsd: Any = writer.sheets[data_sheet]
        wsd.hide()

        m_rows = len(monthly_plot) + 1
        w_rows = len(weekly_plot) + 1
        y_rows = len(yearly_plot) + 1
        i_rows = len(per_invoice_top) + 1

        # ===== charts on a dedicated Dashboard sheet =====
        dash: Any = writer.book.add_worksheet("Dashboard")
        dash.write(0, 0, "Amazon Flex – Earnings Dashboard")

        # Monthly earnings (column)
        ch_month = wb.add_chart({"type": "column"})
        ch_month.set_title({"name": "Monthly Earnings (last 12 months)"})
        ch_month.set_x_axis({"name": "Month", "num_font": {"size": 9}, "label_position": "low"})
        ch_month.set_y_axis({"name": "Amount"})
        ch_month.add_series({
            "name":       "Monthly Total",
            "categories": f"={data_sheet}!$A$2:$A${m_rows}",
            "values":     f"={data_sheet}!$B$2:$B${m_rows}",
        })

        # Weekly earnings (line) – easier for dense labels
        ch_week = wb.add_chart({"type": "line"})
        ch_week.set_title({"name": "Weekly Earnings (last 10 weeks)"})
        ch_week.set_x_axis({"name": "Week", "num_font": {"size": 9}})
        ch_week.set_y_axis({"name": "Amount"})
        ch_week.add_series({
            "name":       "Weekly Total",
            "categories": f"={data_sheet}!$E$2:$E${w_rows}",
            "values":     f"={data_sheet}!$F$2:$F${w_rows}",
            "marker": {"type": "automatic"},
            "smooth": True,
        })

        # Yearly earnings (column)
        ch_year = wb.add_chart({"type": "column"})
        ch_year.set_title({"name": "Yearly Earnings"})
        ch_year.set_x_axis({"name": "Year"})
        ch_year.set_y_axis({"name": "Amount"})
        ch_year.add_series({
            "name":       "Yearly Total",
            "categories": f"={data_sheet}!$I$2:$I${y_rows}",
            "values":     f"={data_sheet}!$J$2:$J${y_rows}",
        })

        # Top 10 invoices (bar)
        ch_inv = wb.add_chart({"type": "bar"})
        ch_inv.set_title({"name": "Top 10 Invoices (by total)"})
        ch_inv.set_x_axis({"name": "Amount"})
        ch_inv.set_y_axis({"name": "Invoice #"})
        ch_inv.add_series({
            "name":       "Invoice Total",
            "categories": f"={data_sheet}!$M$2:$M${i_rows}",
            "values":     f"={data_sheet}!$N$2:$N${i_rows}",
        })

        # Place charts in a grid on Dashboard
        dash.insert_chart(2, 0, ch_month, {"x_scale": 1.4, "y_scale": 1.2})
        dash.insert_chart(2, 8, ch_week,  {"x_scale": 1.4, "y_scale": 1.2})
        dash.insert_chart(22, 0, ch_year, {"x_scale": 1.4, "y_scale": 1.2})
        dash.insert_chart(22, 8, ch_inv,  {"x_scale": 1.4, "y_scale": 1.2})

    log(f"Excel saved to: {output_path}")
    log("Export complete (with charts).")

def scrape_invoices(
    email: str,
    password: str,
    excel_path: str = "Amazon_Flex_Invoices.xlsx",
    *,
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    use_profile: bool = False,
    profile_path: Optional[str] = None,
    headless: bool = False,
    logger: Optional[Callable[[str], None]] = None,
) -> None:
    """
    Public entry point for the GUI.
    Sets credentials, runs the scrape, writes one-sheet excel with analytics.
    """
    # Set creds to env so run_scrape() can use _load_credentials()
    os.environ["AMAZON_EMAIL"] = email
    os.environ["AMAZON_PASSWORD"] = password

    # Run selenium scrape
    final_summary, details = run_scrape(
        use_profile=use_profile,
        profile_path=profile_path,
        headless=headless,
        start_date=start_date,
        end_date=end_date,
        logger=logger,
    )

    # Write single-sheet Excel with analytics
    excel_output_path = Path(excel_path).expanduser().resolve()
    tmp_path = excel_output_path
    if tmp_path.exists():
        try:
            tmp_path.unlink()
        except Exception:
            pass

    write_one_sheet_with_analytics(
        final_invoice_summary=final_summary,
        invoice_details=details,
        out_path=str(tmp_path),
        logger=logger,
    )
