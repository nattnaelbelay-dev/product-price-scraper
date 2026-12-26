# Product Price Scraper
# Flow: visit shop pages -> read every product -> clean -> Excel report

import time
import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill

# ---------- SETTINGS (change these) ----------
BASE = "https://webscraper.io"
CATEGORIES = {
    "Laptops": "/test-sites/e-commerce/static/computers/laptops",
    "Tablets": "/test-sites/e-commerce/static/computers/tablets",
    "Phones": "/test-sites/e-commerce/static/phones/touch",
}
MAX_PAGES = 20                       # safety limit: pages per category
OUTPUT_FILE = "product_report.xlsx"
# ---------------------------------------------

# STEP 1: Collect the products
products = []        # empty box for every product we find
seen_links = set()   # products we already saved (so no duplicates)

for category, path in CATEGORIES.items():
    for page in range(1, MAX_PAGES + 1):
        url = f"{BASE}{path}?page={page}"
        print("Scraping:", url)

        response = requests.get(url, timeout=15)
        if response.status_code != 200:                  # page did not load
            print("  Could not load this page, skipping.")
            break

        soup = BeautifulSoup(response.text, "html.parser")
        cards = soup.select("div.thumbnail")             # one card = one product
        if not cards:                                    # no cards = last page
            break

        new_on_this_page = 0
        for card in cards:
            title_tag = card.select_one("a.title")
            link = title_tag["href"]
            if link in seen_links:                       # already saved? skip
                continue
            seen_links.add(link)
            new_on_this_page += 1

            rating_tag = card.select_one("p[data-rating]")
            reviews_tag = card.select_one(".review-count")

            products.append({
                "category": category,
                "name": title_tag.get("title", title_tag.text),
                "price": card.select_one(".price").text,
                "rating": int(rating_tag["data-rating"]) if rating_tag else None,
                "reviews": reviews_tag.text if reviews_tag else "0 reviews",
                "link": BASE + link,
            })

        if new_on_this_page == 0:                        # same products again: stop
            break
        time.sleep(1)                                    # be polite to the website

if not products:
    raise SystemExit("No products found. Check your internet or the website.")

# STEP 2: Put products in a table and clean it
df = pd.DataFrame(products)
df["price"] = df["price"].str.replace("$", "", regex=False).str.replace(",", "").astype(float)
df["reviews"] = df["reviews"].str.split().str[0].astype(int)
df = df.sort_values(["category", "price"]).reset_index(drop=True)
print("Products collected:", len(df))

# STEP 3: Make the small summary tables the customer reads first
cheapest = df.loc[df["price"].idxmin()]
priciest = df.loc[df["price"].idxmax()]
most_reviewed = df.loc[df["reviews"].idxmax()]

summary = pd.DataFrame({
    "Metric": ["Total products", "Categories", "Average price",
               "Cheapest product", "Most expensive product", "Most reviewed product"],
    "Value": [len(df), df["category"].nunique(), f"${df['price'].mean():,.2f}",
              f"{cheapest['name']} (${cheapest['price']:,.2f})",
              f"{priciest['name']} (${priciest['price']:,.2f})",
              f"{most_reviewed['name']} ({most_reviewed['reviews']} reviews)"],
})

by_category = df.groupby("category").agg(
    products=("name", "count"),
    average_price=("price", "mean"),
    cheapest=("price", "min"),
    most_expensive=("price", "max"),
).round(2).reset_index()
by_category.columns = ["Category", "Products", "Average price ($)", "Cheapest ($)", "Most expensive ($)"]

by_rating = df["rating"].value_counts().sort_index().reset_index()
by_rating.columns = ["Rating (stars)", "Number of products"]

products_table = df[["category", "name", "price", "rating", "reviews", "link"]].copy()
products_table.columns = ["Category", "Product", "Price ($)", "Rating (stars)", "Reviews", "Link"]

# STEP 4: Write the Excel report (one sheet per table)
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    summary.to_excel(writer, sheet_name="Summary", index=False)
    products_table.to_excel(writer, sheet_name="Products", index=False)
    by_category.to_excel(writer, sheet_name="By Category", index=False)
    by_rating.to_excel(writer, sheet_name="By Rating", index=False)
    workbook = writer.book

    # make every sheet look professional
    for sheet in workbook.worksheets:
        for cell in sheet[1]:                                  # header row
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        sheet.freeze_panes = "A2"                              # header stays visible
        for column in sheet.columns:                           # fit column width
            longest = max(len(str(c.value or "")) for c in column)
            sheet.column_dimensions[column[0].column_letter].width = min(longest + 3, 60)

    # Products sheet: filter buttons, money format, clickable links
    sheet = workbook["Products"]
    sheet.auto_filter.ref = sheet.dimensions
    for row in sheet.iter_rows(min_row=2):
        row[2].number_format = '"$"#,##0.00'                   # Price column
        row[5].hyperlink = row[5].value                        # Link column
        row[5].style = "Hyperlink"

    # a bar chart on two sheets
    for name, title, value_column in [("By Category", "Average price per category ($)", 3),
                                      ("By Rating", "Number of products per star rating", 2)]:
        sheet = workbook[name]
        last = sheet.max_row
        chart = BarChart()
        chart.title = title
        chart.legend = None
        chart.x_axis.delete = False                            # show the names
        chart.y_axis.delete = False                            # show the numbers
        chart.add_data(Reference(sheet, min_col=value_column, min_row=1, max_row=last),
                       titles_from_data=True)
        chart.set_categories(Reference(sheet, min_col=1, min_row=2, max_row=last))
        chart.series[0].graphicalProperties.solidFill = "1F4E78"
        chart.width, chart.height = 18, 9
        sheet.add_chart(chart, "H2")

print(f"Done! Report saved to {OUTPUT_FILE}")
