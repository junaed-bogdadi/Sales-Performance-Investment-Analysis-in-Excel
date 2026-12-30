# Sales Performance & Investment Analysis in Excel

**Microsoft Excel | Sales Analytics | Financial Modeling | Capital Budgeting**

An end-to-end analytics portfolio project for **Bengal Tech Distribution**, a fictional technology distributor. It combines a full year of transaction-level sales analysis with investment appraisal and budget-constrained project selection.

[Open the Excel workbook](./Complete_Excel_Project_Solved.xlsx) · [Download the workbook](https://github.com/junaed-bogdadi/Sales-Performance-Investment-Analysis-in-Excel/raw/refs/heads/main/Complete_Excel_Project_Solved.xlsx)

## Executive Summary

| FY 2025 metric | Result |
|---|---:|
| Net revenue | BDT 57,644,050 |
| Gross profit | BDT 11,592,176 |
| Gross profit margin | 20.11% |
| Annual revenue target | BDT 82,000,000 |
| Target achievement | 70.30% |
| Revenue shortfall | BDT 24,355,950 (29.70%) |
| Units sold | 2,222 |
| Sales transaction lines | 720 |

**Sales decision:** Actual revenue fell short of target in every month. Investigate target calibration and performance gaps, particularly in Team B.

**Investment decision:** Select Warehouse Expansion at the 12% base discount rate. It delivers the highest feasible NPV (BDT 316,589.62) under a BDT 2 million budget, using 90% of available capital.

## Contents

- [Business objectives](#business-objectives)
- [Data and workbook](#data-and-workbook)
- [Methodology and metrics](#methodology-and-metrics)
- [Sales performance](#sales-performance)
- [Investment appraisal](#investment-appraisal)
- [Capital allocation](#capital-allocation)
- [Time value of money](#time-value-of-money)
- [Business recommendations](#business-recommendations)
- [Assumptions and limitations](#assumptions-and-limitations)
- [How to explore the workbook](#how-to-explore-the-workbook)
- [Author](#author)

## Business Objectives

- Measure revenue, profitability and target achievement across months, salespeople, teams, regions, product categories and channels.
- Identify revenue concentration and areas for performance improvement.
- Evaluate four investment proposals using discounted cash flows, NPV and profitability index (PI).
- Test the effect of discount-rate changes and identify the highest-NPV feasible project combination.

## Data and Workbook

**Period:** January–December 2025 · **Currency:** Bangladeshi taka (BDT) · **Data:** Synthetic educational dataset, not real company results.

| Input dataset | Grain / size |
|---|---|
| Sales | 720 unique sales lines, 60 per month |
| Salespeople | 6 employees, 3 teams and 3 regions |
| Targets | 72 monthly salesperson targets |
| Projects | 4 investment proposals |
| Cashflows | 20 project-year records (5 years per project) |
| TVM_Cases | 5 independent financial exercises |

The solved workbook contains 15 worksheets:

| Worksheet(s) | Purpose |
|---|---|
| Start Here | Original practice instructions and scenario |
| Sales Dashboard | Sales KPIs, charts and supporting summaries |
| Investment Dashboard | Project valuation, risk and selected investment |
| Sales, Salespeople, Targets | Transaction inputs, employee mapping and monthly targets |
| Projects, Cashflows, TVM_Cases | Investment inputs, cash flows and financial exercises |
| Sales Analysis | Monthly salesperson performance and ranking |
| Annual Summary, Monthly Summary, Segment Summary | Annual, monthly and segment-level analysis |
| Investment Work | Discount-rate sensitivity and all 16 project combinations |
| Findings | Summary and recommendations |

## Methodology and Metrics

1. Validate unique Sale_ID values, data formats and salesperson/month target grain.
2. Map employee, team and region with XLOOKUP; derive month-start dates.
3. Calculate net revenue, costs and gross profit at the transaction-line level.
4. Aggregate sales and targets using SUMIFS and COUNTIFS; rank salespeople and compare monthly trends.
5. Discount project cash flows and calculate NPV and PI; test 8%, 12% and 16% discount rates.
6. Evaluate all binary project combinations and present results using Excel dashboards.

| Metric | Calculation |
|---|---|
| Gross sales | Quantity × unit price |
| Discount amount | Gross sales × discount rate |
| Net revenue | Gross sales − discount amount |
| COGS | Quantity × unit cost |
| Gross profit | Net revenue − COGS |
| Gross margin | Total gross profit / total net revenue |
| Target achievement | Actual net revenue / target |
| Target variance | Actual net revenue − target |
| MoM growth | (Current revenue − prior revenue) / prior revenue |
| Weighted discount | Total discount amount / total gross sales |
| NPV | Present value of future inflows − initial investment |
| Profitability index | Present value of future inflows / initial investment |

Excel techniques include structured tables, XLOOKUP, SUMIFS, COUNTIFS, IF, ranking formulas, SUMPRODUCT, NPV, PV, FV, RATE, NPER, PMT and formula-driven charts. Targets are summed once per month and salesperson, not once per transaction.

## Sales Performance

### Monthly revenue vs. target

![Monthly revenue versus target, January to December 2025](./1_img.png)

*Actual and target revenue by month, in BDT.*

- Highest monthly revenue: **May — BDT 5,265,000**.
- Lowest monthly revenue: **June — BDT 4,281,400**.
- May-to-June revenue declined by **18.68%**.
- All 12 months fell short of the company-wide sales target, although individual salespeople sometimes achieved their monthly targets.

| Month | Net revenue (BDT) | Target (BDT) |
|---|---:|---:|
| Jan | 4,921,750 | 7,400,000 |
| Feb | 5,078,450 | 6,600,000 |
| Mar | 4,419,450 | 7,000,000 |
| Apr | 4,503,075 | 7,000,000 |
| May | 5,265,000 | 6,400,000 |
| Jun | 4,281,400 | 6,800,000 |
| Jul | 4,474,425 | 6,800,000 |
| Aug | 4,640,950 | 6,800,000 |
| Sep | 4,888,300 | 6,800,000 |
| Oct | 4,998,575 | 7,000,000 |
| Nov | 4,963,775 | 7,000,000 |
| Dec | 5,208,900 | 6,400,000 |

### Salesperson performance

![Annual revenue by salesperson](./2_img.png)

*Revenue comparison across all six salespeople; the table is ranked by revenue.*

| Rank | Salesperson | Team | Revenue (BDT) | Target (BDT) | Achievement |
|---:|---|---|---:|---:|---:|
| 1 | Imran | C | 11,667,400 | 13,800,000 | 84.55% |
| 2 | Sadia | C | 10,021,725 | 12,800,000 | 78.29% |
| 3 | Arif | A | 9,686,625 | 14,200,000 | 68.22% |
| 4 | Nabila | A | 9,441,925 | 12,800,000 | 73.77% |
| 5 | Rafi | B | 9,343,350 | 14,400,000 | 64.88% |
| 6 | Mitu | B | 7,483,025 | 14,000,000 | 53.45% |

Imran leads both revenue and annual target achievement. No salesperson reached 100% of the annual target. Mitu has the largest absolute target shortfall (BDT 6,516,975). Revenue rank and target variance should be evaluated separately. The workbook labels achievement of at least 100% as Achieved, 80% to below 100% as Watch, and below 80% as Below Target.

### Team and region performance

![Annual revenue by sales team](./3_img.png)

| Team | Region | Revenue (BDT) | Revenue share |
|---|---|---:|---:|
| C | Khulna | 21,689,125 | 37.63% |
| A | Dhaka | 19,128,550 | 33.18% |
| B | Chattogram | 16,826,375 | 29.19% |

Team C contributes the most revenue. Team B contributes the least, but this alone does not establish the cause of its performance. Each team maps to one region in this dataset; their revenue figures are therefore identical at the two aggregation levels.

### Product category performance

![Annual revenue by product category](./5_img.png)

| Category | Revenue (BDT) | Revenue share | Gross margin |
|---|---:|---:|---:|
| Laptop | 41,925,000 | 72.73% | 20.21% |
| Monitor | 13,996,800 | 24.28% | 19.73% |
| Accessories | 1,722,250 | 2.99% | 20.81% |

Laptops generate nearly three-quarters of revenue and the largest absolute gross profit. Accessories have the highest gross margin percentage, but they generate a much smaller share of revenue. Increasing their sales is a hypothesis to test, not a guaranteed path to higher profit.

### Sales channel performance

| Channel | Revenue (BDT) | Revenue share | Gross margin |
|---|---:|---:|---:|
| Corporate | 20,087,100 | 34.85% | 19.99% |
| Online | 19,556,300 | 33.93% | 20.12% |
| Retail | 18,000,650 | 31.23% | 20.24% |

Corporate leads revenue, while Retail has the highest gross margin percentage by a small margin. Revenue shares may not total exactly 100% because of rounding.

## Investment Appraisal

The workbook compares four projects over five years. Initial investment is incurred at time zero, annual net cash inflows are discounted assuming year-end timing, and the base discount rate is 12%.

- Capital budget: **BDT 2,000,000**
- Projects: **4**
- Scenarios: **8%, 12%, 16%**

### Base-case results

![Project net present value at the 12 percent base discount rate](./4_img.png)

*Positive and negative NPV for the four proposed investment projects, in BDT.*

| Project | Cost (BDT) | NPV (BDT) | PI |
|---|---:|---:|---:|
| P01 — Warehouse Expansion | 1,800,000 | 316,589.62 | 1.176 |
| P02 — Online Store | 950,000 | 212,429.14 | 1.224 |
| P03 — Automation System | 1,250,000 | 11,671.67 | 1.009 |
| P04 — Training Centre | 800,000 | -301,363.38 | 0.623 |

A positive NPV indicates modeled value creation, while PI greater than 1 indicates discounted inflows exceed the initial investment. Positive standalone NPV is an eligibility signal, not proof that a project should be included in a budget-constrained portfolio.

### Sensitivity analysis

| Project | NPV at 8% | NPV at 12% | NPV at 16% |
|---|---:|---:|---:|
| Warehouse Expansion | 561,093.95 | 316,589.62 | 109,175.35 |
| Online Store | 357,476.12 | 212,429.14 | 90,107.91 |
| Automation System | 147,448.51 | 11,671.67 | -103,997.22 |
| Training Centre | -240,445.29 | -301,363.38 | -352,784.63 |

*All NPV values are in BDT.*

Warehouse Expansion and Online Store remain positive across the three modeled rates. Automation is sensitive to the discount rate and becomes negative at 16%; the Training Centre remains negative throughout.

## Capital Allocation

The optimization maximizes combined NPV subject to total investment cost not exceeding BDT 2,000,000. Each project can be included at most once. The evaluation enumerates all 2^4 = 16 possible combinations, including no investment; six meet the budget.

| Feasible combination | Cost (BDT) | Combined NPV (BDT) |
|---|---:|---:|
| **Warehouse Expansion** | **1,800,000** | **316,589.62** |
| Online Store | 950,000 | 212,429.14 |
| Automation System | 1,250,000 | 11,671.67 |
| No investment | 0 | 0.00 |
| Online Store + Training Centre | 1,750,000 | -88,934.24 |
| Training Centre | 800,000 | -301,363.38 |

Warehouse Expansion maximizes feasible NPV, leaving **BDT 200,000** unallocated (90% budget utilization). Online Store has the highest PI, but does not maximize absolute value creation under this budget. The calculation assumes project cash flows and costs are additive, with no modeled interactions between projects.

## Time Value of Money

| Excel function | Modeled result |
|---|---:|
| FV — Future value of BDT 500,000 at 8% for 5 years | BDT 734,664.04 |
| PV — Present value of BDT 1,000,000 discounted at 10% for 4 years | BDT 683,013.46 |
| RATE — Annual growth to turn BDT 600,000 into BDT 900,000 in 5 years | 8.45% |
| NPER — Years required for BDT 400,000 to double at 9% | 8.04 years |
| PMT — Year-end annual savings to reach BDT 1,500,000 at 8% over 6 years | BDT 204,473.08 |

## Business Recommendations

| Finding | Proposed action |
|---|---|
| 29.70% annual revenue shortfall | Investigate target calibration, demand and salesperson-level variance before revising targets. |
| Team B is the lowest-revenue team | Investigate segment mix and coach using both target variance and attainment; avoid attributing the difference to geography alone. |
| Laptops contribute 72.73% of revenue | Monitor concentration risk and test category diversification while tracking gross profit. |
| Warehouse Expansion has the highest feasible NPV | Prioritize further validation of its business case and projected cash flows under the modeled budget. |
| Automation is rate-sensitive; Training Centre has negative NPV | Reassess assumptions before committing capital. |

## Assumptions and Limitations

- This is a synthetic educational project; the results are not evidence about a real business.
- A sales record represents a transaction line, not necessarily a unique order. No separate order identifier is available.
- Gross profit excludes VAT, shipping, overhead and returns; it is not net profit.
- January month-over-month growth is N/A because December 2024 is not included.
- Targets exist at the month–salesperson grain only; category and channel targets are not supplied.
- Discount-rate sensitivity tests three rates, keeping projected cash flows unchanged. Future outcomes are uncertain and no probabilistic risk assessment is implied.
- The PNG previews are static charts, not interactive dashboard screenshots. The Excel workbook contains the dashboard sheets and formulas.
- The Start Here sheet retains the original unsolved practice-project instructions; the supplied workbook has completed formulas and dashboards.
- Several summary formulas use fixed cell ranges; recalculation updates existing inputs, but adding new rows may require extending formula ranges. Investment selection cells are editable; after changing assumptions, review the combination table and update selected flags as appropriate.

## How to Explore the Workbook

1. Download [Complete_Excel_Project_Solved.xlsx](./Complete_Excel_Project_Solved.xlsx).
2. Open it in desktop Microsoft Excel (Microsoft 365 or Excel 2021 or later recommended for XLOOKUP support).
3. Start with **Sales Dashboard** and **Investment Dashboard**; use **Monthly Summary**, **Annual Summary**, **Segment Summary** and **Investment Work** for supporting calculations.
4. Review the source data in **Sales**, **Salespeople**, **Targets**, **Projects** and **Cashflows**.
5. If experimenting with inputs, save a separate copy and recalculate Excel formulas before interpreting the output. The original workbook and chart files are unchanged.

## Author

**Junaed Bogdadi** — [GitHub profile](https://github.com/junaed-bogdadi)

Project focus: Excel-based business analytics, financial decision modeling, and decision-oriented reporting.
