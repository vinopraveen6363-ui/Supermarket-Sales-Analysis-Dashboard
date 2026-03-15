# Supermarket Sales Analysis Dashboard  
*Sales Performance Tracking (2021–2025)*  

---

## **1. Project Overview**  
This project presents a comprehensive **sales analysis dashboard** built in Microsoft Excel using transaction data from a supermarket chain. The dashboard provides key business metrics, trends, and insights to support data-driven decision-making. The dataset contains **over 1,000 sales records** from 2021 to 2025, covering multiple regions, product categories, and payment modes.

**Objective:**  
To analyze sales performance, profitability, and unit sales across different dimensions—time (year, month), product categories, and regions—and to present the findings through an interactive and visually intuitive Excel dashboard.

---

## **2. Dataset Description**  
The dataset used is a fictional supermarket sales dataset (`supermarket_sales_2021_2025_dates.csv`). It includes the following fields:

| Column Name      | Description                                      |
|------------------|--------------------------------------------------|
| Order Date       | Date of transaction (dd-mm-yyyy)                 |
| Region           | Geographic region (East, West, North, South)     |
| Category         | Product category (e.g., Snacks, Beverages, Dairy)|
| Product Name     | Specific product sold                            |
| Customer Name    | Name of the customer                             |
| City             | City of transaction                              |
| Payment Mode     | Payment method (Cash, Card, UPI)                 |
| Sales            | Revenue from the transaction                     |
| Quantity         | Number of units sold                             |
| Profit           | Profit earned from the transaction               |

**Time Period:** January 2021 – December 2025  
**Total Records:** 1,000+ transactions  
**Total Revenue (Dashboard):** ₹328,084.51  
**Total Profit:** ₹56,544.28  
**Total Units Sold:** 5,937  
**Overall Profit Margin:** 17.23%

---

## **3. Data Preparation & Cleaning (Excel)**  
Before building the dashboard, the raw data was processed using Excel to ensure accuracy and consistency. Key steps included:

- **Date Formatting:** The `Order Date` column was originally in text format (e.g., `01-02-2024`). It was converted to Excel date format using the `DATEVALUE` function or Text-to-Columns feature to enable proper time-based analysis.
- **Extracting Year and Month:** Two new columns were created to separate the year and month from the order date for easier filtering and grouping:
  - **Year:** Extracted using the formula `=YEAR([@[Order Date]])`
  - **Month:** Extracted using `=TEXT([@[Order Date]], "mmm")` to display abbreviated month names (Jan, Feb, etc.). This allows seamless use in pivot tables and slicers.

  Example of extracted data:

| Order Date | Year | Month |
|------------|------|-------|
| 01-02-2024 | 2024 | Feb   |
| 30-12-2024 | 2024 | Dec   |
| 11-05-2023 | 2023 | May   |
| 15-07-2024 | 2024 | Jul   |
| ...        | ...  | ...   |

- **Consistency Check:** Verified that all numeric fields (Sales, Quantity, Profit) contain valid numbers; removed any rows with missing critical values.
- **Categorization:** Grouped products into meaningful categories for aggregation.
- **Calculated Fields:** Added a `Profit %` column (`Profit / Sales`) for margin analysis.
- **Named Ranges & Tables:** Converted data into an Excel Table (`Ctrl+T`) for dynamic range expansion and easier pivot table referencing.

---

## **4. Dashboard Design & Components**  


The dashboard was created using **PivotTables**, **PivotCharts**, **Slicers**, and **Formulas** to enable interactivity. The layout includes:

### **Key Performance Indicators (KPIs)** – Top Section  
- **Total Revenue:** ₹328,084.51  
- **Total Profit:** ₹56,544.28  
- **Total Units Sold:** 5,937  
- **Profit %:** 17.23%  

These metrics are calculated using `SUMIFS` and `GETPIVOTDATA` to update dynamically with slicer selections.

### **Interactive Filters (Slicers)**  
- **Year:** 2021, 2022, 2023, 2024, 2025  
- **Month:** Jan to Dec  
- **Region:** East, North, South, West  
- **Payment Mode:** Cash, Card, UPI  

These slicers allow users to drill down into specific time periods, regions, or payment methods.

### **Monthly Sales Trend Chart**  
A **line chart** displays total sales (in ₹) across months, enabling identification of seasonal peaks and troughs. The chart updates based on selected year(s) and region.

### **Unit Sales by Product (Bar Chart)**  
Horizontal bar chart showing top products by units sold:  
- Toothpaste  
- Dishwashing Liquid  
- Cheddar Cheese  
- Breakfast Cereal  
- Basmati Rice  
- Laundry Detergent  
- Ballpoint Pens  

The chart highlights best-selling items and helps inventory planning.

### **Revenue by Product Category (Donut Chart)**  
Visual breakdown of revenue across product categories such as Snacks, Beverages, Personal Care, Dairy, and Household. This reveals which categories contribute most to the bottom line.

### **Regional Performance (Bar Chart)**  
A bar chart shows total sales by region:  
- **West**  
- **East**  
- **North**  
- **South**  

Allows comparison of regional sales and profit contributions.

---

## **5. Key Insights & Findings**  
From the dashboard analysis, the following insights were derived:

1. **Top Selling Products**  
   - **Toothpaste** leads in unit sales, followed by **Dishwashing Liquid** and **Cheddar Cheese**.  
   - High-volume products should be prioritized for stock replenishment and promotional offers.

2. **Most Profitable Categories**  
   - **Personal Care** and **Beverages** generate the highest profit margins.  
   - Cross-selling opportunities exist between these categories.

3. **Regional Performance**  
   - **West** region contributes the highest revenue, while **North** shows the lowest.  
   - Further investigation into North’s underperformance (e.g., marketing, pricing) could improve results.

4. **Seasonal Trends**  
   - Sales peak during **December** and **January** (holiday season) and dip in **February–March**.  
   - Targeted campaigns during low months could smooth revenue.

5. **Payment Mode Preference**  
   - **Card** payments dominate, indicating customer trust in digital transactions.  
   - UPI usage is growing, especially in urban areas.

6. **Profit Margin Analysis**  
   - Overall profit margin is **17.23%**, with some products (e.g., Basmati Rice) having lower margins despite high sales.  
   - Price adjustments or cost reduction strategies may be needed for low-margin items.

---

## **6. Tools & Techniques Used**  
- **Microsoft Excel** – PivotTables, PivotCharts, Slicers, Formulas (SUMIFS, GETPIVOTDATA, VLOOKUP, YEAR, TEXT)  
- **Data Visualization** – Line charts, bar charts, donut charts, KPI cards  
- **Data Cleaning** – Text-to-columns, date functions, remove duplicates  
- **Interactive Dashboard Design** – Slicer connections, dynamic ranges, conditional formatting  

---

## **7. Business Recommendations**  
Based on the insights, the following actions are suggested:

- **Increase stock** of high-demand products (Toothpaste, Dishwashing Liquid) to avoid stockouts.
- **Launch targeted promotions** in the North region to boost sales.
- **Bundle products** from high-margin categories (Personal Care + Beverages) to increase average order value.
- **Offer discounts** during low-sales months (Feb–Mar) to stabilize revenue.
- **Monitor payment trends** and optimize checkout options for UPI/card users.

---

## **8. Conclusion**  
This Excel dashboard successfully transforms raw transaction data into actionable business intelligence. It enables stakeholders to monitor sales performance, identify trends, and make informed decisions. The interactive filters empower users to explore data from multiple perspectives, making it a valuable tool for daily operations and strategic planning. The extraction of year and month from the order date was a critical step in enabling time-based analysis and dynamic filtering.

### ** Prepared by: Praveen kumar U
### **Date: 14 March 2026 

