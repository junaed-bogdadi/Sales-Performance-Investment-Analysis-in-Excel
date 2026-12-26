# Sales Performance & Investment Analysis in Excel

![Sales Performance and Investment Analysis](./cover.png)

<p align="center">
  <strong>Financial Analytics • Sales Performance • Capital Budgeting</strong><br>
  Microsoft Excel | FY 2025 | Synthetic Business Case
</p>

<p align="center">
  <a href="#project-overview">Overview</a> ·
  <a href="#sales-performance-analysis">Sales Analysis</a> ·
  <a href="#investment-evaluation">Investment Analysis</a> ·
  <a href="#business-recommendations">Recommendations</a> ·
  <a href="./Complete_Excel_Project_Solved.xlsx">Excel Workbook</a>
</p>

---

## Executive Summary

This end-to-end Excel project evaluates the annual sales performance and investment opportunities of **Bengal Tech Distribution**, a fictional technology distribution business.

It combines operational reporting, profitability measurement, target analysis, discounted cash flow valuation, and capital allocation in a single Excel workbook.

| Financial KPI | FY 2025 Result |
| :--- | ---: |
| Net Revenue | **BDT 57,644,050** |
| Gross Profit | **BDT 11,592,176** |
| Gross Profit Margin | **20.11%** |
| Annual Revenue Target | BDT 82,000,000 |
| Target Achievement | **70.30%** |
| Revenue Shortfall | BDT 24,355,950 |
| Units Sold | 2,222 |
| Sales Transactions (Line Items) | 720 |

> **Investment Decision:** At a 12% discount rate and a BDT 2 million capital budget, warehouse expansion is the optimal feasible investment, delivering an estimated BDT 316,589.62 NPV.

[View the Complete Excel Workbook](./Complete_Excel_Project_Solved.xlsx)

---

## Project Overview

### Business Problem

Management needs to understand whether sales teams are achieving their objectives, which products and salespeople contribute most to revenue, and how limited investment capital should be allocated to maximize expected financial value.

### Business Objectives

- Measure revenue, gross profit, and gross margin.
- Evaluate sales target achievement and monthly growth.
- Identify top-performing salespeople and teams.
- Analyze product category and sales channel performance.
- Evaluate potential investment opportunities.
- Calculate Net Present Value (NPV) and Profitability Index (PI).
- Perform discount rate sensitivity analysis.
- Optimize capital allocation within a predefined budget.

---

## Dataset Overview

The project uses synthetic business data covering January to December 2025. All monetary figures are expressed in Bangladeshi Taka (BDT).

| Dataset | Description |
| :--- | :--- |
| Sales Data | 720 transaction line items |
| Salespeople | 6 sales representatives |
| Sales Teams | 3 teams |
| Regions | Dhaka, Chattogram, and Khulna |
| Product Categories | Laptop, Monitor, and Accessories |
| Sales Channels | Corporate, Online, and Retail |
| Sales Targets | 72 monthly salesperson targets |
| Investment Projects | 4 investment proposals |
| Cash Flow Forecast | 5 years per investment project |
| TVM Cases | 5 financial modeling exercises |

---

## Tools & Technologies

| Category | Techniques |
| :--- | :--- |
| Primary Tool | Microsoft Excel |
| Data Preparation | Excel Tables, Data Formatting, Date Normalization |
| Lookup Functions | XLOOKUP |
| Analytical Functions | SUMIFS, COUNTIFS, RANK, IF, SUMPRODUCT |
| Financial Functions | PV, FV, RATE, NPER, PMT, NPV |
| Financial Modeling | Discounted Cash Flow, Profitability Index |
| Investment Analysis | Capital Budgeting, Sensitivity Analysis |
| Visualization | Excel Charts and Formula-Driven Dashboards |

---

## Analytical Workflow

1. Data Preparation and Validation
2. Data Transformation
3. Financial KPI Calculation
4. Sales Performance Analysis
5. Target and Variance Analysis
6. Investment Evaluation
7. Discount Rate Sensitivity Analysis
8. Capital Allocation Optimization
9. Dashboard Development
10. Business Insights and Recommendations

---

## Financial KPI Calculations

| Metric | Calculation |
| :--- | :--- |
| Gross Sales | Quantity × Unit Price |
| Discount Amount | Gross Sales × Discount Rate |
| Net Revenue | Gross Sales − Discount Amount |
| COGS | Quantity × Unit Cost |
| Gross Profit | Net Revenue − COGS |
| Gross Margin | Gross Profit ÷ Net Revenue |
| Target Achievement | Actual Revenue ÷ Revenue Target |
| Target Variance | Actual Revenue − Revenue Target |
| Month-over-Month Growth | (Current Revenue − Previous Revenue) ÷ Previous Revenue |
| Discounted Cash Flow | Future Cash Flow ÷ (1 + Discount Rate)^Year |
| Net Present Value | Present Value of Inflows − Initial Investment |
| Profitability Index | Present Value of Inflows ÷ Initial Investment |

---

## Sales Performance Analysis

### 1. Monthly Revenue vs Target

![Monthly Revenue vs Target](./1_img.png)

#### Key Insights

- Actual revenue remained below monthly targets throughout 2025.
- May recorded the highest monthly revenue at BDT 5.27 million.
- June recorded the lowest monthly revenue at BDT 4.28 million.
- Annual target achievement was 70.30%.
- The total annual revenue shortfall was BDT 24.36 million.

The results indicate a need to review sales targets, monitor monthly performance, and investigate the factors contributing to revenue shortfalls.

---

### 2. Salesperson Performance Analysis

![Salesperson Revenue](./2_img.png)

| Salesperson | Team | Revenue (BDT) | Target Achievement | Rank |
| :--- | :---: | ---: | ---: | ---: |
| Imran | C | 11,667,400 | 84.55% | 1 |
| Sadia | C | 10,021,725 | 78.29% | 2 |
| Arif | A | 9,686,625 | 68.22% | 3 |
| Nabila | A | 9,441,925 | 73.77% | 4 |
| Rafi | B | 9,343,350 | 64.88% | 5 |
| Mitu | B | 7,483,025 | 53.45% | 6 |

#### Key Insights

- Imran generated the highest annual revenue.
- Sadia ranked second in overall revenue performance.
- Mitu recorded the lowest annual target achievement.
- None of the six salespeople achieved 100% of their annual sales targets.

Revenue ranking and target achievement should be monitored separately to provide a more comprehensive assessment of individual performance.

---

### 3. Team and Regional Performance

![Team Revenue](./3_img.png)

| Team | Region | Revenue (BDT) | Revenue Contribution |
| :---: | :--- | ---: | ---: |
| Team C | Khulna | 21,689,125 | 37.63% |
| Team A | Dhaka | 19,128,550 | 33.18% |
| Team B | Chattogram | 16,826,375 | 29.19% |

#### Key Insights

- Team C generated the highest annual revenue.
- Khulna contributed 37.63% of total company revenue.
- Team C also achieved the highest team gross margin of approximately 20.36%.
- Team B requires closer performance monitoring.

---

### 4. Product Category Performance

![Category Revenue](./5_img.png)

| Product Category | Revenue (BDT) | Revenue Share | Gross Margin |
| :--- | ---: | ---: | ---: |
| Laptop | 41,925,000 | 72.73% | 20.21% |
| Monitor | 13,996,800 | 24.28% | 19.73% |
| Accessories | 1,722,250 | 2.99% | 20.81% |

#### Key Insights

- Laptops were the largest revenue-generating product category.
- Approximately 73% of total revenue came from laptop sales.
- Accessories generated the highest gross margin percentage despite having the lowest revenue contribution.
- Product concentration represents a potential business risk.

---

### 5. Sales Channel Performance

| Sales Channel | Revenue (BDT) | Revenue Share |
| :--- | ---: | ---: |
| Corporate | 20,087,100 | 34.85% |
| Online | 19,556,300 | 33.93% |
| Retail | 18,000,650 | 31.23% |

The corporate channel generated the highest revenue. However, revenue was relatively evenly distributed across all three sales channels.

---

## Investment Evaluation

### Capital Budgeting Analysis

Four potential investment projects were evaluated using discounted cash flow analysis over a five-year forecast horizon.

| Investment Parameter | Value |
| :--- | ---: |
| Available Capital Budget | BDT 2,000,000 |
| Base Discount Rate | 12% |
| Investment Horizon | 5 Years |
| Number of Investment Projects | 4 |

### Net Present Value Analysis

![Project NPV Analysis](./4_img.png)

| Investment Project | Initial Investment (BDT) | NPV (BDT) | Profitability Index | Standalone Decision |
| :--- | ---: | ---: | ---: | :--- |
| Warehouse Expansion | 1,800,000 | **316,589.62** | 1.176 | Accept |
| Online Store | 950,000 | 212,
