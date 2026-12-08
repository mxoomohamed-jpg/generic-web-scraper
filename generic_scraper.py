
import csv
import json
import time
import logging
from pathlib import Path
from urllib.parse import urljoin

import html
import requests
from bs4  import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


# ==================================
# 1. Logging
# ==================================

Path("logs").mkdir(parents=True, exist_ok=True)

logging.basicConfig(
    filename="logs/scraper.log",
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

logger = logging.getLogger(__name__)


# ==================================
# 2. Load configuration
# ==================================

def load_config():

    with open("config.json", "r", encoding="utf-8") as file:
        config = json.load(file)

    required = [
        "start_url",
        "item_selector",
        "fields",
        "request_settings",
        "output"
    ]

    for key in required:
        if key not in config:
            raise ValueError(f"Missing configuration: {key}")

    if not config["fields"]:
        raise ValueError("Fields cannot be empty")

    if not config["start_url"].startswith(("http://", "https://")):
        raise ValueError("Invalid website URL")

    if not config["item_selector"].strip():
        raise ValueError("Item selector cannot be empty")

    unique_field = config.get("unique_field")

    if unique_field not in config["fields"]:
        raise ValueError("Invalid unique_field")

    settings = config["request_settings"]

    if settings["timeout"] <= 0:
        raise ValueError("Timeout must be positive")

    if settings["retries"] < 0:
        raise ValueError("Retries cannot be negative")

    if settings["delay"] < 0:
        raise ValueError("Delay cannot be negative")

    
    for field, field_config in config["fields"].items():

        if isinstance(field_config, str):
            if not field_config.strip():
                raise ValueError(f"Invalid selector for field: {field}")

        elif isinstance(field_config, dict):

            selector = field_config.get("selector")
            extraction_type = field_config.get("type", "text")

            if not isinstance(selector, str) or not selector.strip():
                raise ValueError(f"Invalid selector for field: {field}")

            if extraction_type not in ["text", "attribute", "class"]:
                raise ValueError(f"Invalid extraction type for field: {field}")

            if extraction_type == "attribute":
                attribute = field_config.get("attribute")

                if not isinstance(attribute, str) or not attribute.strip():
                    raise ValueError(f"Missing attribute for field: {field}")

        else:
            raise ValueError(f"Invalid field configuration: {field}")


    # Support old string format
    if isinstance(field_config, str):
        if not field_config.strip():
            raise ValueError(f"Invalid selector for field: {field}")

    # Support new dictionary format
    elif isinstance(field_config, dict):

        selector = field_config.get("selector")
        extraction_type = field_config.get("type", "text")

        if not isinstance(selector, str) or not selector.strip():
            raise ValueError(f"Invalid selector for field: {field}")

        if extraction_type not in ["text", "attribute", "class"]:
            raise ValueError(f"Invalid extraction type for field: {field}")

        if extraction_type == "attribute":
            attribute = field_config.get("attribute")

            if not isinstance(attribute, str) or not attribute.strip():
                raise ValueError(f"Missing attribute for field: {field}")

    else:
        raise ValueError(f"Invalid field configuration: {field}")

    return config


# ==================================
# 3. Create HTTP session
# ==================================

def create_session(retries):

    session = requests.Session()

    retry_strategy = Retry(
        total=retries,
        backoff_factor=1,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"]
    )

    adapter = HTTPAdapter(max_retries=retry_strategy)

    session.mount("https://", adapter)
    session.mount("http://", adapter)

    session.headers.update({
        "User-Agent": "PortfolioScraper/1.0"
    })

    return session


# ==================================
# 4. Fetch website page
# ==================================


def fetch_page(session, url, timeout):

    response = session.get(
        url,
        timeout=timeout
    )

    response.raise_for_status()

    soup = BeautifulSoup(
        response.content,
        "html.parser"
    )

    return soup



# ==================================
# 5. Extract records
# ==================================


def extract_records(soup, config):

    records = []

    items = soup.select(config["item_selector"])

    for item in items:

        record = {}

        for field, settings in config["fields"].items():

            # Support old configuration format
            if isinstance(settings, str):
                settings = {
                    "selector": settings,
                    "type": "text"
                }

            selector = settings["selector"]
            extraction_type = settings.get("type", "text")

            element = item.select_one(selector)

            if not element:
                record[field] = ""
                continue

            if extraction_type == "text":

                value = element.get_text(
                    separator=", ",
                    strip=True
                )

            elif extraction_type == "attribute":

                attribute = settings["attribute"]
                value = element.get(attribute, "")

                if isinstance(value, list):
                    value = " ".join(value)

                value = urljoin(
                    config["start_url"],
                    value
                )

            elif extraction_type == "class":

                class_index = settings.get("class_index", 0)
                classes = element.get("class", [])

                value = (
                    classes[class_index]
                    if len(classes) > class_index
                    else ""
                )

            else:
                raise ValueError(
                    f"Unsupported extraction type: {extraction_type}"
                )

            record[field] = html.unescape(value)

        records.append(record)

    return records



# ==================================
# 6. Save CSV
# ==================================

def save_csv(data, fields, folder, filename):

    output_folder = Path(folder)
    output_folder.mkdir(parents=True, exist_ok=True)

    file_path = output_folder / f"{filename}.csv"

    with open(
        file_path,
        "w",
        newline="",
        encoding="utf-8-sig"
    ) as file:

        writer = csv.DictWriter(
            file,
            fieldnames=fields
        )

        writer.writeheader()
        writer.writerows(data)

    logger.info("CSV saved: %s", file_path)

    return file_path


# ==================================
# 7. Save Excel
# ==================================

def save_excel(data, fields, folder, filename):

    output_folder = Path(folder)
    output_folder.mkdir(parents=True, exist_ok=True)

    file_path = output_folder / f"{filename}.xlsx"

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Scraped Data"

    sheet.append(fields)

    for record in data:

        row = [
            record.get(field, "")
            for field in fields
        ]

        sheet.append(row)

    # Style header
    for cell in sheet[1]:

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            start_color="1F4E78",
            end_color="1F4E78",
            fill_type="solid"
        )

        cell.alignment = Alignment(
            horizontal="center"
        )

    # Adjust column widths
    for column in sheet.columns:

        max_length = max(
            len(str(cell.value or ""))
            for cell in column
        )

        sheet.column_dimensions[
            column[0].column_letter
        ].width = min(max_length + 3, 60)

    workbook.save(file_path)

    logger.info("Excel saved: %s", file_path)

    return file_path


# ==================================
# 8. Main scraper
# ==================================

def main():

    config = load_config()

    settings = config["request_settings"]

    session = create_session(
        settings["retries"]
    )

    url = config["start_url"]

    data = []
    seen = set()
    visited_pages = set()

    print("\nStarting Generic Web Scraper...\n")

    try:

        while url:

            if url in visited_pages:
                logger.warning("Repeated URL detected: %s", url)
                break

            visited_pages.add(url)

            print("Scraping:", url)

            soup = fetch_page(
                session,
                url,
                settings["timeout"]
            )

            records = extract_records(
                soup,
                config
            )

            print("Records found:", len(records))

            for record in records:

                unique_value = record[
                    config["unique_field"]
                ]

                if unique_value and unique_value not in seen:

                    seen.add(unique_value)
                    data.append(record)

            next_selector = config.get(
                "next_page_selector"
            )

            next_page = (
                soup.select_one(next_selector)
                if next_selector
                else None
            )

            if next_page and next_page.get("href"):

                next_url = urljoin(
                    url,
                    next_page["href"]
                )

                url = next_url

                time.sleep(settings["delay"])

            else:

                url = None

    except requests.RequestException as error:

        logger.exception("Request failed: %s", error)

        print("\nRequest failed:", error)

    except Exception as error:

        logger.exception("Unexpected scraping error")

        print("\nUnexpected error:", error)

    finally:

        session.close()

    if not data:

        print("\nNo data extracted.")
        return

    fields = list(config["fields"].keys())

    folder = config["output"]["folder"]
    filename = config["output"]["filename"]

    csv_file = save_csv(
        data,
        fields,
        folder,
        filename
    )

    excel_file = save_excel(
        data,
        fields,
        folder,
        filename
    )

    print("\nCompleted successfully!")
    print("Total records:", len(data))
    print("CSV:", csv_file)
    print("Excel:", excel_file)

    logger.info(
        "Scraping completed. Total records: %s",
        len(data)
    )


# ==================================
# 9. Run application
# ==================================

if __name__ == "__main__":

    try:

        main()

    except (
        ValueError,
        KeyError,
        OSError,
        json.JSONDecodeError
    ) as error:

        logger.exception("Application error")

        print("\nApplication Error:", error)
