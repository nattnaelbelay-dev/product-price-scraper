# Product Price Scraper (Python)

A Python tool that collects product data from an online shop and delivers a
**clean, ready-to-use Excel report** with summaries and charts.

Demo site: [webscraper.io e-commerce test site](https://webscraper.io/test-sites/e-commerce/static)
(a practice shop made for scraping).

## What the customer gets

One Excel file (`product_report.xlsx`) with 4 sheets:

| Sheet | What it shows |
|---|---|
| **Summary** | Total products, number of categories, average price, cheapest / most expensive / most reviewed product |
| **Products** | Every product: category, name, price, star rating, number of reviews and a clickable link. Filter buttons on every column |
| **By Category** | Products, average / lowest / highest price per category + bar chart |
| **By Rating** | How many products have each star rating + bar chart |

## Sample output

**Summary sheet**

![Summary sheet](<Product summry png.PNG>)

**Products sheet**

![Products sheet](<Product -product(png).PNG>)

**Average price per category**

![Average price per category](<product-by category(png).PNG>)

**Products per star rating**

![Products per rating](<product by Ratting(png).PNG>)

## Features

- Collects **laptops, tablets and phones** from all pages (automatic page-by-page scraping)
- Removes duplicate products
- Turns text like `"$1,178.99"` into real numbers, so you can sort, filter and calculate
- Professional Excel formatting: colored headers, frozen header row, auto column width, money format
- Waits 1 second between requests to be polite to the website
- Settings at the top of the file: categories, page limit, output file name

## Tech stack

Python 3.10+ · requests · BeautifulSoup · Pandas · openpyxl

## How to run

```bash
pip install -r requirements.txt
python product_scraper.py
```

The report `product_report.xlsx` appears in the same folder.

## How it works (4 steps)

1. **Collect:** visit every category page and read each product card
2. **Clean:** convert prices and review counts into numbers, remove duplicates
3. **Summarize:** calculate averages, cheapest / most expensive product, counts per category
4. **Report:** write everything into a formatted Excel file with charts

## Adapting it for your project

The same steps work for most online shops. For a new website, change the web address and
the CSS selectors in STEP 1 (the lines that find the product name, price, rating and link).

## Note

Only scrape websites that allow it. This demo uses a practice site made for that purpose.

