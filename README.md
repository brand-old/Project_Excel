# Olist Brazilian E-Commerce – End-to-End Excel Analysis

A formula-driven Excel project answering six business questions on a Brazilian online marketplace
(108,633 order items · 95,122 orders · 92,075 customers · 2,914 sellers · Oct 2016 – Aug 2018).

**Main file:** `Olist_Excel_Analysis.xlsx` (about 37 MB, about 650,000 live formulas, zero formula errors)

## Research questions and headline answers

| # | Sheet | Question | Headline finding |
|---|-------|----------|------------------|
| 1 | `Q1_Retention` | What does retention look like, and why? | Only **2.1%** of customers buy again on a later day (3.0% if same-day split baskets are counted). Cohort retention is about 0.5% in month 1 and does not improve in newer cohorts. Repeat customers bring only 5.6% of revenue. Repeat rate varies by first-order category (3.9% fashion bags vs 1.4% electronics). |
| 2 | `Q2_Sellers` | What makes some sellers perform better? | The top 10% of sellers earn **67%** of revenue. Revenue tracks order volume (r = 0.80) and category breadth, not price or lateness. A seller missing its own shipping deadline makes an item **4.0×** as likely to arrive late. |
| 3 | `Q3_Categories` | Which categories drive revenue and complaints? | 17 of 73 categories make 80% of revenue. A Service-Risk Index (complaint-exposure proxy) flags office_furniture (index 181) as the worst category. 2 core categories are "fix first". |
| 4 | `Q4_Geography` | How does geography affect freight and delivery time? | Same-state vs 2,001–3,000 km shipments: freight rises **×2.7** and delivery time from 7.9 to 20.9 days. São Paulo sellers ship 71% of items. Distance explains cost and baseline time but not lateness (r = 0.19). |
| 5 | `Q5_Complaint_Signals` | What do negative reviews say? | **Review data is not in the supplied file**, so this sheet uses a delivery-failure proxy. 6.8% of orders are late, and the carrier leg explains about 87% of the extra delay. It includes a complaint-theme map marking what is and is not observable. |
| 6 | `Q6_Payments` | How do payments and instalments relate to order value? | Credit cards are 77% of orders. Instalments scale with basket value (paid-in-full card orders average R$101, 9–10 instalments average R$390). Card orders are 1.15× the value of boleto orders. |

`Synthesis` connects all six answers: a story chain, state-level and category-level correlation matrices, and prioritised actions.
At state level, late-delivery rate vs repeat rate has r = −0.44, the strongest link to retention in the data.

## Workbook structure

```
README · Q1…Q6 · Synthesis                  analysis sheets (Approach → Inputs → Tables → Charts → Key findings)
Data_Dictionary · Cleaning_Log              documentation + live reconciliation checks (all PASS)
Geo_Ref                                     state coordinates (assumption) + 27×27 haversine distance matrix
Data_Sellers · Data_Orders · Data_Items     clean data at seller / order / item grain
```

* Analysis uses **named ranges** (`I_Price`, `O_Seq`, `S_Rev` …) so formulas read like sentences, e.g. `=COUNTIFS(O_Seq,1,O_GenRep,1)`.
* Blue text on yellow = editable assumption (thresholds, weights, bands). Everything downstream recalculates.
* Key-finding sentences are themselves formulas, so they update with the inputs.

## Data preparation

The source CSV is a pre-joined extract that repeats each item once per payment record.
`etl/prep.py` (uses `etl/etl.py`) removes the duplicates, converts the dates, maps the category names to English, builds the order and seller grains, and writes the derived columns (customer order sequence, cohort month, hand-off breach flag and so on).
Simple derived columns (delivery days, delay days, distance, month index) are live Excel formulas in the data sheets.
The `Data_Dictionary` sheet lists the Excel equivalent of every Python-derived column.
Integrity checks on the `Cleaning_Log` sheet tie totals back across the grains.

```
python etl/prep.py          # needs the raw CSV; produces the tables written into the workbook
```

## Excel skills shown

COUNTIFS / SUMIFS / AVERAGEIFS · INDEX-MATCH · RANK · PERCENTILE · LARGE · CORREL · SLOPE · SUMPRODUCT · EDATE · IFERROR · named ranges · cohort analysis · Pareto analysis · weighted scoring models · confidence margins · conditional-format heat-maps · combo and scatter charts · reconciliation checks.

## Limitations

* No review scores or text in the supplied file. Q5 and the "complaints" half of Q3 rely on delivery-failure proxies, not observed complaints.
* Geography is state-level (capital-city coordinates); same-state distance is 0 km.
* The data is pre-filtered to delivered orders, so cancellations and non-delivery are almost invisible.
* Correlations are descriptive, not causal. Instalment interest and costs are not in the data.
