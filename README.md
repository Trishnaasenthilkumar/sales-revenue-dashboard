# Sales & Revenue Analysis Dashboard

An interactive dashboard that imports sales data, tracks KPIs and generates business insights. It runs fully in the browser, so imported files are not uploaded anywhere.

![Dashboard](dashboard.png)

## Features
- Import from **Excel (.xlsx/.xls)**, **CSV** or a **SQLite database (.db)**
- KPIs: total revenue, orders, units, average order value, profit, month-on-month growth
- Charts: monthly revenue trend, top products, revenue by category and region
- Filters (date range, product) and slicers (region, category); charts are clickable
- Automatic business insights and a product performance table
- Export the filtered data as CSV

## Tech stack
HTML, CSS, JavaScript, Chart.js, SheetJS, sql.js. Python (openpyxl, sqlite3) generates the sample data.

## How to run
Open `index.html` in a browser (internet is needed to load the libraries).

## Input format
Required columns: `Date`, `Product`, and `Revenue` (or `Quantity` + `Unit Price`).
Optional: `Order ID`, `Category`, `Region`, `Quantity`, `Cost` or `Profit`.
Dates: `YYYY-MM-DD` or `DD-MM-YYYY`. For databases, the `sales` table is read (else the first table).

## Project structure
```
index.html          page layout
style.css           styling
app.js              import, cleaning, filters, KPIs, charts, insights
data.js             built-in sample data
generate_data.py    creates the sample data
sample_sales.*      sample CSV, Excel and SQLite files
dashboard.png       dashboard image
```

## Data note
The sample data is **synthetic** (randomly generated) and does not belong to any real company.
