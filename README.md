# 📊 PR2 Sales Analyzer — Excel Analytics Project

> **An end-to-end Excel analytics project covering conditional formatting, regression modeling, what-if scenarios, pivot tables, and an interactive KPI dashboard — built on a 200-row retail sales dataset.**

---

## 🖼️ Dashboard Preview

![Sales Dashboard](dashboard.png)

---

## 🎯 Project Objectives

This project demonstrates **advanced Excel data analysis techniques** applied to real-world retail sales data. It covers the full analytics pipeline — from raw data cleaning to executive-ready visual storytelling.

---

## 🛠️ Skills & Techniques Applied

| # | Technique | Description |
|---|-----------|-------------|
| 1 | **Conditional Formatting** | Highlighted Top 10 customers by total purchase value |
| 2 | **What-If Analysis** | Modeled the impact of discount rates (5%–30%) on total profit |
| 3 | **Linear Regression** | Ran Sales vs Profit regression using the Data Analysis Toolpak |
| 4 | **Descriptive Statistics** | Generated full statistical summaries (mean, std, skewness, kurtosis, etc.) |
| 5 | **Custom Formatting** | Added ↑/↓ arrows to monthly sales growth indicators |
| 6 | **Timestamp Column** | Created dynamic timestamps using `NOW()` |
| 7 | **High-Value Customer Lookup** | Used `INDEX()`, `MATCH()`, `GROUPBY()` combination to identify VIP customers |
| 8 | **Pivot Tables** | Analyzed total sales by Region × Product Category |
| 9 | **Data Visualization** | Created bar, line, and pie charts for KPI reporting |
| 10 | **Dashboard Design** | Consolidated all insights into a single executive dashboard |

---

## 📈 Key Insights

### 🔢 Descriptive Statistics (200 transactions)

| Metric | Sales (₹) | Profit (₹) | Quantity |
|--------|-----------|-----------|----------|
| **Mean** | 976.09 | 341.44 | 9.99 |
| **Median** | 976.72 | 332.26 | 10 |
| **Std Dev** | 299.27 | 135.77 | 5.65 |
| **Min** | 258.51 | 64.63 | 1 |
| **Max** | 1,923.66 | 769.46 | 19 |

---

### 📉 Linear Regression — Sales vs Profit

```
Profit = 394.00 + 1.70 × Sales
```

| Stat | Value |
|------|-------|
| R² | **0.598** — Sales explains ~60% of profit variation |
| Multiple R | 0.773 (strong positive correlation) |
| F-Statistic | 294.72 (p < 0.001 — highly significant) |
| Observations | 200 |

---

### 💸 What-If: Discount Rate Impact on Profit

| Discount Rate | Projected Profit (₹) |
|---------------|----------------------|
| 5% | 11,336.92 |
| 10% | 9,757.18 |
| 15% | 8,177.44 |
| 20% | 6,597.70 |
| 25% | 5,017.96 |
| 30% | 3,438.22 |

> ⚠️ Each 5% increase in discount reduces profit by ~₹1,580 — a 14% drop per step.

---

### 🌍 Regional Sales by Category

| Category | Central | East | North | South | West |
|----------|---------|------|-------|-------|------|
| Books | 11,297 | 11,389 | 8,037 | 9,588 | 6,691 |
| Clothing | 12,200 | 2,401 | 8,423 | 8,394 | 10,509 |
| Electronics | 6,621 | 2,870 | 8,192 | 11,989 | 11,372 |
| Furniture | 4,877 | 7,592 | 6,978 | 7,983 | 9,183 |
| Office Supplies | 8,473 | 8,189 | 3,346 | 2,295 | 6,328 |

---

### 📦 Category-wise Quantity Sold

| Category | Quantity | Share |
|----------|----------|-------|
| Books | 523 | 26% |
| Electronics | 418 | 21% |
| Clothing | 386 | 19% |
| Furniture | 354 | 18% |
| Office Supplies | 318 | 16% |

---

### 📅 Monthly Sales Trend

| Month | Sales (₹) | Growth |
|-------|-----------|--------|
| Jan | 14,915 | — |
| Feb | 14,006 | ↓ -6.1% |
| Mar | 17,655 | ↑ +18.4% |
| Apr | 22,242 | ↑ +49.1% 🔝 Peak |
| May | 18,507 | ↓ -24.1% |
| Jun | 20,188 | ↑ +35.4% |
| Jul | 11,609 | ↓ -22.2% |
| Aug | 10,092 | ↓ -32.3% 🔻 Low |
| Sep | 20,533 | ↑ +37.7% |
| Oct | 14,215 | ↓ -4.7% |
| Nov | 20,135 | ↑ +35.0% |
| Dec | 11,120 | ↓ -25.4% |

---

## 📁 File Structure

```
PR_2_Analyzer.xlsx
├── 📋 Project Instructions     — Task overview and objectives
├── 📊 Dashboard               — Executive KPI dashboard
├── 📉 Linear Regression       — Sales vs Profit regression output
├── 📐 Descriptive Stats       — Full statistical summary
├── 💸 What If                 — Discount impact scenario table
├── 🔄 Pivot_Tables            — Regional × Category breakdown
├── 🥧 Cat_vs_Sales            — Quantity by product category
└── 📅 Monthly_Sales           — Month-wise sales with growth rates
```

---

## 💡 Tools & Functions Used

```excel
= INDEX()       MATCH()       GROUPBY()
= NOW()         VLOOKUP()     IF()
= AVERAGE()     STDEV()       MIN() / MAX()
= Data Analysis Toolpak → Regression, Descriptive Statistics, Histogram
= Pivot Tables, Slicers, Conditional Formatting Rules
```

---

## 🚀 How to Use

1. **Open** `PR_2_Analyzer.xlsx` in Microsoft Excel (2016 or later recommended)
2. **Enable** the Data Analysis Toolpak via `File → Options → Add-ins`
3. **Navigate** using the sheet tabs at the bottom
4. **Start** with the `Dashboard` sheet for a full visual summary

---

## 👤 Author
Chirag Modi

**Made as part of Advanced Excel Analytics training**  
*Showcasing data analysis, business intelligence, and Excel-based storytelling skills*

---

*⭐ If you found this project useful, feel free to star or fork it!*
