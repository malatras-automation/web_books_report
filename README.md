# Web-Books-Report
Scrapes book listings from a web page, extracts title, price (£), and star rating (1★-5★), computes summary metrics and rating counts, and exports an Excel report to books_report.xlsx with a star-rating distribution chart.
# What it does
- Scrapes book listings from the target website (`books.toscrape.com`).
- Extracts title, price (£), and star rating (1★-5★).
- Computes summary metrics and rating counts.
- Creates and exports the formatted report to the Excel workbook file books_report.xlsx with a star-rating distribution chart.

# Example output
![Report](pdf_invoices_report.PNG)

# How to run
Run:

```
python web_books_report.py
```

The report is saved as `books_report.xlsx`

# Skills shown
openpyxl, loops, data cleaning, Excel automation, pathlib, nested loops, working with multiple files, input validation, error handling, PDF data extraction (pdfplumber), functions, duplicate detection, date validation  

# Notes
- The target website (`books.toscrape.com`) is a sandbox site designed for web scraping practice.
- The script scrapes only the first page of listings (20 books per run).
- In older Excel versions, prices may display without trailing zeros (e.g., 50.1 instead of 50.10), even though the underlying values are accurate.

# Author
Michalis Malatras, Electrical Engineer, learning Python for industrial automation
