"""
web_books_report.py is a Python script that scrapes book listings across pages,
extracts title, price (£), and star rating (1★-5★), computes summary metrics and rating counts,
and exports an Excel report to books_report.xlsx with a star-rating distribution chart.
"""

# --- Imports ---
import time
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList

URL = "https://books.toscrape.com/"

# --- Multi-Page Collection ---
all_books = []
current_url = URL
MAX_PAGES = 100

page = 1

while current_url is not None:
    if page > MAX_PAGES:
        print(f"⚠️ Reached safety limit ({MAX_PAGES} pages). Stopping loop.")
        break

    response = requests.get(current_url, timeout=10)
    response.raise_for_status()
    response.encoding = "utf-8"

    soup = BeautifulSoup(response.text, "html.parser")
    books = soup.find_all("article", class_="product_pod")
    all_books.extend(books)
    print(f"Page {page}: {len(books)} books")

    next_tag = soup.find("li", class_="next")
    if next_tag is not None:
        current_url = urljoin(current_url, next_tag.a["href"])
    else:
        current_url = None

    page += 1
    time.sleep(1)

print(f"Total collected books: {len(all_books)}")

# --- Workbook Initialization ---
report_wb_out = Workbook()
books_ws = report_wb_out.active
books_ws.title = "Books"
books_ws.append(["Title", "Price(£)", "Stars(★)"])

star_map = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}

total = 0.0
count = 0
rating_counts = {1: 0, 2: 0, 3: 0, 4: 0, 5: 0}

for book in all_books:
    title = book.h3.a["title"]
    price_text = book.find("p", class_="price_color").get_text()
    price = float(price_text.replace("£", ""))
    total += price
    count += 1

    stars = None
    star_tag = book.find(class_="star-rating")
    if star_tag is not None:
        for c in star_tag.get("class", []):
            if c in star_map:
                stars = star_map[c]

    books_ws.append([title, price, stars])

    if stars in rating_counts:
        rating_counts[stars] += 1

average = total / count if count else 0.0

# --- Terminal Summary ---
print(f"Total: £{total:.2f}")
print(f"average: £{average:.2f}")

last_book_row = 1 + count
for row in range(2, last_book_row + 1):
    books_ws[f"B{row}"].number_format = "0.00"

#report_ws_out.append([])
#report_ws_out.append(["Total books:", count])
#report_ws_out.append(["Total (£)", round(total, 2)])
#report_ws_out.append(["Average(£)", round(average, 2)])
#report_ws_out.append(["5-star books:", rating_counts[5]])

# --- Export to Excel ---
books_ws.column_dimensions["A"].width = 85
books_ws.column_dimensions["B"].width = 12
books_ws.column_dimensions["C"].width = 12
#report_ws_out.column_dimensions["D"].width = 5
#report_ws_out.column_dimensions["E"].width = 6
#report_ws_out.column_dimensions["F"].width = 6
#report_ws_out.column_dimensions["G"].width = 4

summary_ws = report_wb_out.create_sheet(title="summary")

summary_rows = [
    ("Total books:", count, "0"),
    ("Total (£)", round(total, 2), "0.00"),
    ("Average(£)", round(average, 2), "0.00"),
    ("5-star books:", rating_counts[5], "0"),
]

for idx, (label, value, num_fmt) in enumerate(summary_rows, start = 1):
    summary_ws[f"A{idx}"] = label
    cell = summary_ws[f"B{idx}"]
    cell.value = value
    cell.number_format = num_fmt

summary_ws["D1"] = "Rating"
summary_ws["E1"] = "Books"


for star_level in range(1, 6):
    row_idx = star_level + 1
    summary_ws[f"D{row_idx}"] = f"{star_level}★"
    summary_ws[f"E{row_idx}"] = rating_counts[star_level]

# --- Chart ---
chart = BarChart()
chart.y_axis.scaling.min = 0
chart.varyColors = False
chart.legend = None   

data = Reference(summary_ws, min_col=5, min_row=1, max_row=6)
cats = Reference(summary_ws, min_col=4, min_row=2, max_row=6)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)

chart.title = "Books by Star Rating"
chart.x_axis.title = None
chart.y_axis.title = "Number of Books"

chart.x_axis.delete = False
chart.y_axis.delete = False

chart.title.overlay = False
chart.y_axis.title.overlay = False

chart.width = 18
chart.height = 9

chart.dataLabels = DataLabelList()
chart.dataLabels.showVal = True
chart.dataLabels.showSerName = False
chart.dataLabels.showCatName = False
chart.dataLabels.showLegendKey = False

summary_ws.add_chart(chart, "G2")

summary_ws.column_dimensions["A"].width = 18
summary_ws.column_dimensions["B"].width = 14
summary_ws.column_dimensions["D"].width = 10
summary_ws.column_dimensions["E"].width = 10

output_file = Path("books_report.xlsx").resolve()
report_wb_out.save(output_file)
print(f"📊 Excel Report saved to: {output_file}")