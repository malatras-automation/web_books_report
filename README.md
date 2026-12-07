# Web-Books-Report
Scrapes book listings from a web page, extracts title, price (£), and star rating (1★-5★), computes summary metrics and rating counts, and exports an Excel report to books_report.xlsx with a star-rating distribution chart.
# What it does
- Scrapes book listings from the target website (`books.toscrape.com`).
- Extracts title, price (£), and star rating (1★-5★).
- Computes summary metrics and rating counts.
- Creates and exports the formatted report to the Excel workbook file books_report.xlsx with a star-rating distribution chart.

# Example output
![Report](web_books_report.PNG)

# How to run
Run:

```
python web_books_report.py
```

The report is saved as `books_report.xlsx`

# Skills shown
HTTP Requests & Error Handling, validating responses, HTML Parsing (BeautifulSoup), & Data Extraction (html.parser), CSS Class Inspection & Mapping, data Cleaning & aggregation, frequency Counting with Dictionaries, Excel Report Formatting (`openpyxl`), Excel Chart generation(openpyxl, BarChart), Exporting tabular records, summary rows, and a `1★`–`5★` rating distribution table. 

# Notes
- The target website (`books.toscrape.com`) is a sandbox site designed for web scraping practice.
- The script scrapes only the first page of listings (20 books per run).
- In older Excel versions, prices may display without trailing zeros (e.g., 50.1 instead of 50.10), even though the underlying values are accurate.
- In real projects, I check the site’s Terms of Service and robots.txt, and prefer an official API when available.

# Author
Michalis Malatras, Electrical Engineer, learning Python for industrial automation
