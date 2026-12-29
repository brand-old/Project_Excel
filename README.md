# Olist Brazilian E-Commerce – Excel Analysis

A formula-driven Excel project answering business questions on a Brazilian online marketplace.
This project analyses the Olist Brazilian e-commerce dataset: about 113,000 rows covering orders from October 2016 to August 2018. Each row links an order item to its customer, seller, product category, payment details, freight cost, and purchase-to-delivery timestamps.

## Research questions

1. What does retention look like, and why?
2. What makes some sellers perform better?
3. Which categories drive revenue and complaints?
4. How does geography affect freight and delivery time?
5. What do negative reviews say?
6. How do payments and instalments relate to order value?
7. Produce a coherent insight and suggest ways to improve performance.



## Data exploration

1. Observations on the raw data
- By reviewing the columns for row counts, missing values and date ranges, it was found that there were 113,390 rows, but the file held only about 95,000 orders.
- The source CSV repeats each item once per payment record.
- There was no review information.
- A bill with two payment methods showed the item twice. This would overstate the revenue.
- There are 6 cancelled orders (7 rows) that still had a "delivered" date.

2. Data preparation
- 4,750 rows with duplicate bills were removed. That left 108,640 item rows.
- The 6 cancelled orders were removed
- The final data is 108,633 items, 95,122 orders, 92,075 customers, 2,914 sellers, 73 product categories and 27 states.
- Converted the dates
- Mapped the category names to English
- Built the order and seller grains
- Created derived columns (customer order sequence, cohort month, hand-off breach flag and so on). Simple derived columns (delivery days, delay days, distance, month index) are live Excel formulas in the data sheets.
- The `Data_Dictionary` sheet lists the Excel equivalent of every Python-derived column.
- Integrity checks on the `Cleaning_Log` sheet tie totals back across the grains.

```
python etl/prep.py          # needs the raw CSV; produces the tables written into the workbook
```

## Data limitations

- There is no review data, so problem statement 5 and the "complaints" part of problem statement 3 use proxies.
- Geography is state-level (capital cities), and same-state distance is treated as 0 km.
- The data only has delivered orders, so cancellations and non-delivery are almost invisible.
- Correlation does not prove cause. State and category correlations use only 27 and 20 points. Instalment interest and costs are not in the data.
- Some helper columns came from Python, but each one is documented with its Excel equivalent.


## Workbook structure

## Excel skills shown

COUNTIFS / SUMIFS / AVERAGEIFS · INDEX-MATCH · RANK · PERCENTILE · LARGE · CORREL · SLOPE · SUMPRODUCT · EDATE · IFERROR · named ranges · cohort analysis · Pareto analysis · weighted scoring models · confidence margins · conditional-format heat-maps · combo and scatter charts · reconciliation checks.

