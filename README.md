# Institutional Financial & Market Data Analytics Portfolio

**Prepared by:** Tapaswani Guru | **Passed CFA Level I** | **Location:** Mumbai, India  
**Core Stack:** Microsoft Excel (Dynamic Arrays, PivotTables) · Power Query (ETL) · Power BI (DAX, VertiPaq Data Modeling) · Financial & Index Methodology  
**Connect:** [LinkedIn](https://www.linkedin.com/in/tapaswani-g-ba7a36218/) · [Email](mailto:tapa2001swani@gmail.com)

> **Model Integrity Note:** All workbooks are built from scratch using structured ETL pipelines and institutional financial methodologies. To protect template architecture, raw `.xlsx` and `.pbix` files are not hosted publicly—**live Excel and Power BI models are available for real-time screen-share walkthroughs upon request.**

---

## Portfolio Overview

| # | Project | Primary Domain | Technical Stack | Core Analytical Deliverable |
| :--- | :--- | :--- | :--- | :--- |
| **1** | **Global Macro Currency Arbitrage & Hedged Index Engine** | FX Risk & Index Hedging | Power BI, DAX, Power Query (ETL), Excel (`LET`) | CIRP Fair Forward pricing, ±INR 0.05 arbitrage detection & 1-Yr Forward Hedge Alpha |
| **2** | **Equity Index Rebalancing & Corporate Action Stress-Test** | Index Maintenance | Excel, Laspeyres Divisor, `XLOOKUP` | HDFC Bank Free Float expansion (75% → 85%) & index continuity modeling |
| **3** | **ESG Data Standardization & Industry-Relative Rating Pipeline** | ESG & Market Data | Power Query (ETL), GICS, `FILTER`, `PERCENTRANK.INC` | Multi-unit emissions normalization (tCO2e), sector-peer proxy & implied rating engine |
| **4** | **Institutional Mutual Fund Performance & Tracking Error Dashboard** | Portfolio Analytics | Power Query (Inner Join, Unpivot), PivotTables, Slicers | Cross-border holiday calendar alignment, Tracking Error & Information Ratio analytics |

---

## 1. Global Macro: Currency Risk & Arbitrage Terminal (Power BI + Excel)

**Business Problem:** Indian institutional investors holding USD-denominated US equities (modeled on an **MSCI USA Index** USD/INR framework) face unhedged FX depreciation risk alongside asynchronous cross-border market feeds that introduce missing-value gaps.

**Methodology & Architecture:**
* **Automated ETL & Exception Handling:** Engineered a Power Query staging pipeline with disabled raw-feed loads to optimize VertiPaq memory, applying Last Observation Carried Forward (LOCF) fill-down logic with an automated exception audit log.
* **Quantitative Valuation:** Built a Covered Interest Rate Parity (CIRP) pricing model comparing theoretical fair 1-Year forwards against market quotes to flag actionable arbitrage dislocations exceeding a `±INR 0.05` transaction-cost threshold.
* **Interactive Analytics:** Upgraded the analytical prototype into a dark-mode Power BI executive terminal featuring filter-context-safe DAX measures, compliance signal filtering (`EXECUTE TRADE` vs. `MARKET EFFICIENT`), and rolling evaluation-window controls.

### Live Interactive Demo (Power BI Terminal)
![Power BI Live Interactive Demo](images/01_FX_Live_Demo.gif)

### Executive Dashboard Views
**Power BI Terminal (V2 — Production View):**
![Power BI Currency Risk & Arbitrage Terminal](images/01_FX_Arbitrage_PowerBI.png)

**Excel Analytical Prototype (V1 — Dynamic Array Engine):**
![Excel CIRP & FX Arbitrage Engine](images/02_FX_Arbitrage_Excel.png)

<details>
<summary><strong>▶ Inspect Core DAX Architecture & Filter-Context Logic</strong></summary>

To prevent compliance-signal cross-filtering from distorting portfolio-level hedge valuation, the terminal hedge alpha measure isolates date evaluation inside a cleaned filter context using `REMOVEFILTERS` without resorting to row-by-row iterators (`SUMX`):

```dax
Terminal Hedge Alpha (INR) =
CALCULATE (
    VAR LatestDate = MAX ( Macro_Engine[Date] )
    RETURN
        CALCULATE (
            SUM ( Macro_Engine[Hedged_INR] ) - SUM ( Macro_Engine[Unhedged_INR] ),
            Macro_Engine[Date] = LatestDate
        ),
    REMOVEFILTERS ( Macro_Engine[Arb_Signal] )
)
```

* **Zero-Blank KPI Handling:** Actionable arbitrage day counts append `+ 0` to `CALCULATE(COUNTROWS(...), KEEPFILTERS(...))` so intersecting slicer filters with zero breaches render `0` cleanly rather than `(Blank)` while preserving active slicer context.
* **VertiPaq Efficiency:** Raw staging queries disable worksheet/model load so only the unified fact table consumes RAM.

</details>

---

## 2. Equity Index Rebalancing & Corporate Action Stress-Test

**Business Problem:** Significant Foreign Ownership Limit (FOL) / Free Float changes alter constituent index weights and create artificial jumps in benchmark market capitalization unless neutralized through an exact divisor adjustment.

**Methodology & Impact:**
* **Rebalancing Stress-Test:** Simulated a Free Float expansion for **HDFC Bank (75% → 85%)** across a multi-constituent Indian equity basket following institutional float-adjusted market-cap weighting rules.
* **Index Continuity:** Implemented a Laspeyres Divisor adjustment engine ensuring pre-rebalance and post-rebalance index levels remain mathematically continuous despite the float-cap injection.
* **Auditability:** Built a dynamic `XLOOKUP` Weight Audit Panel allowing instant constituent-level inspection of pre/post float market cap, index weight drift, and implied passive fund rebalancing flow direction.

![Equity Index Rebalancing & Corporate Action Stress-Test](images/03_Index_Rebalancing.png)

<details>
<summary><strong>▶ Inspect Core Methodology & Formula Logic</strong></summary>

* **Float-Adjusted Market Cap:** `Total Shares Outstanding × Closing Price × Free Float Factor`
* **Laspeyres Divisor Continuity:**  
  `New Divisor = Old Divisor × (Post-Rebalance Total Float M-Cap / Pre-Rebalance Total Float M-Cap)`
* **Weight Audit Lookup:** Dynamic `XLOOKUP` references link the selected `Audit Ticker` directly to both pre- and post-rebalance constituent arrays to calculate exact basis-point (`bps`) weight shifts with zero manual indexing.

</details>

---

## 3. ESG Data Standardization & Industry-Relative Rating Pipeline

**Business Problem:** Corporate Scope 1 & 2 greenhouse gas disclosures arrive in inconsistent reporting units (Million MT vs. Thousand MT) and suffer from voluntary reporting omissions across issuers, preventing direct peer comparisons.

**Methodology & Impact:**
* **Relational ETL & Normalization:** Executed a Power Query relational join across 12 Indian issuers spanning 3 **GICS** sectors, standardizing heterogeneous disclosure units into unified Metric Tons (`tCO2e`) and computing Carbon Intensity (`tCO2e / USD Million Revenue`).
* **Sector-Relative Proxy Estimation:** Automatically identified non-reporting issuers (e.g., BPCL, Grasim, Wipro) and imputed missing carbon intensities dynamically using disclosed GICS sector-peer averages via Excel dynamic arrays (`FILTER` + `AVERAGE`).
* **Implied ESG Tiering:** Ranked each issuer strictly within its GICS peer group via `PERCENTRANK.INC` to assign transparent institutional rating tiers: **Leader (AA–AAA)**, **Average (BB–A)**, and **Laggard (CCC–B)**.

![ESG Data Standardization & Implied Rating Pipeline](images/04_ESG_Standardization.png)

<details>
<summary><strong>▶ Inspect Core Proxy & Sector-Ranking Logic</strong></summary>

* **Unit Standardization (Power Query):** Conditional scaling normalizes `Million MT` (`× 1,000,000`) and `Thousand MT` (`× 1,000`) into standard Metric Tons (`tCO2e`) prior to loading.
* **Dynamic Sector Proxy:** Missing values trigger an array-filtered peer average matching the issuer's exact `GICS_Sector` across company-disclosed peers only—preventing cross-sector contamination (e.g., Energy vs. IT).
* **Peer Percentile Mapping:** `PERCENTRANK.INC` evaluates each issuer's `Final_Intensity` against its filtered GICS sector array so lower carbon intensity maps directly to `Leader (AA–AAA)` status.

</details>

---

## 4. Institutional Mutual Fund Performance & Tracking Error Dashboard

**Business Problem:** Offshore global equity benchmarks continue publishing levels on domestic Indian market holidays (such as Jan 26 Republic Day). Joining raw NAV and benchmark series without calendar alignment introduces artificial return spikes and distorts Tracking Error and Information Ratio metrics.

**Methodology & Impact:**
* **Calendar Alignment (Power Query):** Built an automated Power Query **Inner Join** between domestic fund NAV feeds and offshore benchmark series to strip non-overlapping holiday dates cleanly, then **Unpivoted** Active Equity and Passive Index mandates into a normalized analytical table.
* **Dynamic Mandate Analytics:** Connected the aligned model to PivotTables, interactive Mandate Slicers, and a Daily Tracking Difference divergence chart to contrast Active vs. Passive execution.
* **Institutional Risk Metrics:** Computed Daily Tracking Difference, Annualized Fund & Benchmark Returns, Annualized Active Return, Annualized Tracking Error, and Information Ratio dynamically on calendar-clean returns.

![Institutional Mutual Fund Performance & Tracking Error Dashboard](images/05_MF_Tracking_Error.png)

<details>
<summary><strong>▶ Inspect Core Calendar-Alignment & Risk Formulas</strong></summary>

* **Holiday Alignment:** Power Query `Inner Join` on `Date` retains strictly overlapping trading days across domestic NAV and offshore benchmark feeds, eliminating Republic Day (`26-Jan`) distortion automatically on refresh.
* **Annualized Tracking Error:** `STDEV.S(Daily_Tracking_Diff) × SQRT(252)`
* **Information Ratio:** `Annualized Active Return / Annualized Tracking Error`

</details>

---

*Built for institutional market data, index operations, ESG analytics, and client-service workflows. Reach out via [LinkedIn](https://www.linkedin.com/in/tapaswani-g-ba7a36218/) or [Email](mailto:tapa2001swani@gmail.com) for a live screen-share walkthrough of any model.*
