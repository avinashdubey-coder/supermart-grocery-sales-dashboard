# Supermart Grocery Sales Dashboard

**Student:** Avinash Dubey (`@avinashdubey-coder`) | **Tool used:** Microsoft Excel / WPS Office

## 1. Project overview
This project analyzes 9,994 retail grocery orders across Tamil Nadu (2015–2018) and turns the raw transaction dataset into a clean, easy-to-read Excel management dashboard. It enables non-technical decision-makers to track overall sales growth, category and sub-category performance, discount impact, regional share, and top-performing cities at a glance.

## 2. Dataset
- **Source file:** `data/Supermart_Grocery_Sales_Retail_Analytics_Dataset.csv` (unedited original dataset)
- **Size:** 9,994 rows × 11 columns (`Order ID`, `Customer Name`, `Category`, `Sub Category`, `City`, `Order Date`, `Region`, `Sales`, `Discount`, `Profit`, `State`)
- **Date range:** January 3, 2015 – December 30, 2018
- **Scope:** 7 grocery categories, 23 sub-categories, 5 regions, and 24 cities within Tamil Nadu.

## 3. Data preparation
- **Checks done:** Verified 0 missing/null values, 0 duplicate rows, and standardized the mixed `Order Date` formats into proper Excel date values inside the dashboard workbook (`Raw_Data` tab) while keeping the original CSV untouched in `data/`.
- **Fields created:** Added two derived helper columns on `Raw_Data`: `Year` (`=YEAR(F2)`) and `Year_Month` (`=TEXT(F2,"yyyy-mm")`) to support dynamic annual and monthly aggregations.
- **Data note on cancelled/returned orders:** This dataset records completed grocery sales only (no `Order_Status`, return, or cancellation column is present), so all 9,994 orders are included in sales and profit totals.

## 4. KPI definitions
- **Total Sales** = `=SUM(Raw_Data!H2:H9995)` → **₹1,49,56,982** (₹1.50 Cr)
- **Total Profit** = `=SUM(Raw_Data!J2:J9995)` → **₹37,47,121** (₹37.47 L)
- **Total Orders** = `=COUNTA(Raw_Data!A2:A9995)` → **9,994**
- **Average Order Value (AOV)** = `=IFERROR(Total_Sales/Total_Orders,0)` → **₹1,497**
- **Profit Margin %** = `=IFERROR(Total_Profit/Total_Sales,0)` → **25.1%** (25.05%)
- **Avg Discount %** = `=AVERAGE(Raw_Data!I2:I9995)` → **22.7%** (22.68%)

## 5. Dashboard preview
![Dashboard](screenshots/dashboard.png)

*(A full-page PDF export is also available at [`screenshots/dashboard.pdf`](screenshots/dashboard.pdf).)*

## 6. Key findings
1. **Steady multi-year growth:** Total sales reached **₹1.50 Cr** with **₹37.47 L** in profit (**25.05%** margin) across **9,994 orders**. Annual sales grew consistently every year from **₹29.76 L (2015)** to **₹49.78 L (2018)**, with strong Q4 seasonal peaks.
2. **Top-performing categories:** **Eggs, Meat & Fish** (**₹22.67 L** sales, **₹5.67 L** profit) and **Snacks** (**₹22.38 L** sales, **₹5.68 L** profit, **25.4%** margin) lead the business, while **Oil & Masala** has the lowest sales (**₹20.38 L**) and margin (**24.4%**).
3. **High regional skew and North anomaly:** **West** (3,203 orders) and **East** (2,848 orders) generate **60.5%** of all orders, whereas **North** contains **only 1 order** in the entire dataset.
4. **Top cities in Tamil Nadu:** Out of 24 cities, **Kanyakumari** (**₹7.07 L**), **Vellore** (**₹6.77 L**), and **Bodi** (**₹6.67 L**) lead total revenue.
5. **High baseline discounting:** Discounts average **22.68%** across all orders, yet margins remain healthy around **25%** across every category.

## 7. Recommendations
1. **Capitalize on top categories and Q4 seasonality:** Keep top sub-categories in **Eggs, Meat & Fish** and **Snacks** well stocked ahead of Q4 surges, and bundle slower **Oil & Masala** items to raise basket size.
2. **Investigate North region coverage and grow lagging towns:** Verify whether the single **North** order is a delivery-coverage gap or data-labeling issue, and run targeted local offers outside the top 3 cities (Kanyakumari, Vellore, Bodi).
3. **Test lower discount thresholds:** Pilot reducing average discounts slightly below **22.7%** on high-demand staples to measure whether profit margins expand without hurting order volume.

## 8. How to use the dashboard
Open `dashboard/Supermart_Grocery_Dashboard.xlsx` in Microsoft Excel or WPS Office:
- **`Executive Dashboard`:** Displays 6 live KPI cards, Category Performance Summary table, Category Sales & Profit bar chart, Monthly Trend line chart (2015–2018), and a short Recommendation box.
- **`Sales & Trend`:** Annual and monthly sales/profit tables with an embedded trend line chart.
- **`Category & Sub-Categories`:** All 7 categories and 23 sub-categories ranked by sales with a Top 10 horizontal bar chart.
- **`Region & Discount`:** Region-wise summary with doughnut and bar charts plus a discount-and-margin table by category.
- **`Geographic Performance`:** All 24 Tamil Nadu cities ranked by sales with a Top 10 cities chart.
- **`Raw_Data`:** Cleaned 9,994-row dataset with parsed dates and `Year` / `Year_Month` helper columns.

## 9. Limitations
- All records belong to a single state (**Tamil Nadu**) from 2015 to 2018, so insights do not generalize nationally without newer multi-state data.
- No order status, returns, cancellations, payment method, fulfillment channel, or quantity-per-order columns exist in the source CSV.
