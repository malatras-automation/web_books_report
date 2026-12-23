# web_books_report
Scrapes all book listings from `books.toscrape.com` across paginated pages, extracts title, price (£), and star rating (1★–5★), computes summary metrics and rating counts, and exports a multi-sheet Excel report (`books_report.xlsx`) with a star-rating distribution chart.
# What it does
- Dynamically paginates through all catalog pages using `while`, `li.next`, and `urljoin`, protected by a `MAX_PAGES` safety limit and polite delay (`time.sleep`).
- Extracts title, price (£), and star rating (1★–5★) for all 1,000 books.
- Writes raw records to the `Books` sheet and aggregates KPIs, rating counts, and a `BarChart` to the `Summary` sheet.

# Example output
#![Report](web_books_report.PNG)

![Books sheet](books_sheet.PNG)
![Summary sheet](summary_sheet.PNG)

- **Books sheet:** 1,000 rows (`Title`, `Price(£)`, `Stars(★)`) formatted with two decimals on prices.
- **Summary sheet:** Total books (`1000`), total (`£35070.35`), average (`£35.07`), 5-star count (`196`), `1★–5★` distribution table, and `Books by Star Rating` chart.

# How to run
Run:

```
python web_books_report.py
```

The report is saved as `books_report.xlsx`

# Skills shown
HTTP Requests & Error Handling, Pagination (while, urljoin, MAX_PAGES, time.sleep), HTML Parsing (BeautifulSoup), CSS Class Inspection & Mapping, Data Cleaning & Aggregation, Frequency Counting, Multi-Sheet Excel Formatting (openpyxl), and Chart Generation (BarChart).

# Notes
- The target website (books.toscrape.com) is a sandbox site designed for web scraping practice.
- Τhe script scrapes the full catalog (50 pages / 1,000 books on the current site) and stops early if MAX_PAGES is exceeded.
- In localized Excel setups, decimals may display with a comma (e.g., 35,07) while underlying numeric values remain accurate.
- In real projects, check the site's Terms of Service and robots.txt, and prefer an official API when available.

# Author
Michalis Malatras, Electrical Engineer, learning Python for industrial automation
