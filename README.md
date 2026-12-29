# Olist Brazilian E-Commerce – Excel Analysis

A formula-driven Excel project answering business questions on a Brazilian online marketplace

## Research questions

| S.no. | Sheet | Problem Statement |
|---|-------|----------|------------------|
| 1 | `Q1_Retention` | What does retention look like, and why? |
| 2 | `Q2_Sellers` | What makes some sellers perform better? |
| 3 | `Q3_Categories` | Which categories drive revenue and complaints? |
| 4 | `Q4_Geography` | How does geography affect freight and delivery time? |
| 5 | `Q5_Complaint_Signals` | What do negative reviews say? |
| 6 | `Q6_Payments` | How do payments and instalments relate to order value? |
| 7 | `Synthesis` | Produce a coherent insight and suggest ways to improve performance. |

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
