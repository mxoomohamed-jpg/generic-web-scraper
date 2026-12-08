Generic Web Scraper

A configurable Python web scraper that extracts structured data from websites using CSS selectors.

Features

- Extract data using CSS selectors
- Extract text, HTML attributes, and CSS classes
- Follow pagination automatically
- Avoid duplicate records
- Retry failed HTTP requests
- Export results to CSV and Excel
- Configurable through JSON files
- Logging support
- UTF-8 encoding support

Technologies

- Python
- Requests
- BeautifulSoup4
- OpenPyXL

Installation

Clone the repository:

git clone YOUR_REPOSITORY_URL
cd project-02

Install dependencies:

pip install -r requirements.txt

Configuration

Edit "config.json" to configure:

- Website URL
- Item CSS selector
- Pagination selector
- Data fields
- Extraction methods
- Output filename

Run

python generic_scraper.py

Output

The scraper exports:

- CSV files
- Excel files

Generated files are saved inside the "output/" directory.

Example Project

Tested with Books to Scrape:

https://books.toscrape.com/

Successfully extracted 1,000 book records, including titles, prices, ratings, and product URLs.

Author

GitHub: https://github.com/mxoomohamed-jpg
