# End-to-End E-Commerce Sales & Returns Analytics Pipeline (Excel + VBA)

> **Disclaimer:** This is a portfolio project built with **100% synthetic/simulated data** representing a fictional e-commerce store with 5,000 orders, 60 products, and 12 months of transaction history, intentionally engineered with raw data quality issues to simulate real-world ETL challenges.

---

## Business Problem

Raw operational exports from e-commerce platforms frequently contain data quality defects—such as mixed date formats, inconsistent text casing, unstandardized category labels, null financial values, and unflagged returns or negative-margin lines. Relying on uncleaned data leads to distorted revenue reporting, blind spots in channel performance, and undetected margin erosion.

The objective of this project is to build an automated, end-to-end data cleansing, validation, and dynamic visualization pipeline in Microsoft Excel that transforms messy transactional records into an executive, self-explanatory dashboard.

---

## Methodology

1. **Automated ETL & Data Cleansing (VBA):**
   * Developed a modular VBA macro suite to clean string fields (trimming extra spaces and normalizing casing), standardize category labels against a master lookup table, replace null/blank financial values with `0`, and parse four distinct irregular date formats into valid numeric Excel dates.
   * Built an automated audit trail (`Log_limpieza`) that logs every transformation step and confirms zero errors across all **9,347 transaction lines**.

2. **Data Modeling & Reconciliation (Excel Formulas):**
   * Structured the cleansed dataset into a dynamic master Excel Table (`tbl_base`) incorporating order-level deduplication (`primera_linea`), valid completed-sale flags (`es_venta`), and monthly date buckets (`mes`).
   * Created an automated quality-control reconciliation sheet using `SUMIF`, `SUMPRODUCT`, `COUNTIFS`, and `ROWS` to verify **8,728 valid sale lines**, **$9,743,371.65 in net sales**, **$3,137,724.52 in gross margin**, and **573 returned lines**.

3. **Dynamic Aggregation & Executive Dashboarding:**
   * Built dedicated PivotTables (`PT_KPI`, `PT_Categoria`, `PT_Mes`, `PT_Canal`, `PT_Clientes`, and `PT_Devol`) linked via Report Connections to interactive Slicers (`canal`, `categoria`) and a monthly `Timeline`, alongside a locked hidden filter (`Solo entregados`) to isolate completed sales.
   * Connected top-level KPI cards via `GETPIVOTDATA` for real-time responsiveness across filter selections.
   * Designed five PivotCharts (Combo, Line, Column, Horizontal Bar, and Stacked Column) with insight-driven titles so the dashboard communicates key takeaways at a glance.

---

## Key Findings

* **Overall Revenue & Margin Performance:** Across **4,670 completed orders** (out of 5,000 raw orders), the store generated **$9.74M in net sales** with an average order value (ticket) of **$2,086.38** and a blended gross margin of **32.2% ($3.14M)**.
* **Category Volume vs. Profitability Trade-off:** **Hogar** leads overall performance with **$3.71M in net sales** and a strong **38.5% margin**. In contrast, **Electrónica** ranks second in top-line volume (**$2.98M**) but yields only a **10.0% margin**, whereas **Belleza** delivers **$1.00M** at an industry-leading **61.3% margin**.
* **Channel Concentration:** **Web** generates nearly half of all revenue (**$4.86M / 49.8%**), followed by **App** (**$3.34M / 34.3%**) and **Marketplace** (**$1.54M / 15.8%**).
* **Customer Pareto Distribution:** The **Top 10 customers** drive **$3.59M (36.9%)** of total revenue, led by Diego Ruiz ($1.10M).
* **Return Drivers & Quality Risk:** Out of 8,728 sold lines, **573 lines (6.6%)** were returned, totaling **$633.9k** in reversed revenue. **Electrónica** accounts for **37.3% of all returns (214 cases)**—primarily due to manufacturing defects and shipping damage—while **Ropa** records the highest category return rate at **12.3%**, driven mainly by incorrect sizing and unmet expectations.

---

## Dashboard Preview

![Executive E-Commerce Sales & Returns Dashboard](C:\Users\snoop\Documents\Portfolio\Proyectos (Trabajo Remoto))
