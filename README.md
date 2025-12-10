# Super Store Sales Report - Power BI Project

## 📊 Project Overview

This Power BI project provides comprehensive sales analytics for a retail Super Store, analyzing transactional data across multiple dimensions including customers, products, regions, and profitability. The report delivers actionable insights through interactive visualizations and data-driven metrics.

**Created by:** David Balogun  
**Dataset:** Super Store Normalized  
**Report Type:** Multi-page interactive sales analytics dashboard

---

## 📂 Dataset Description

The Super Store Normalized dataset mirrors real-world retail business operations with **6 interconnected tables**:

| Table Name | Description |
|------------|-------------|
| **Orders** | Detailed transactions including order dates, product and customer IDs, quantity, sales, discount, and profit |
| **Customers** | Customer information such as name, segment, and customer IDs |
| **Locations** | Geographical information linked to customers, including state, city, and postal code |
| **States** | State-level data including assigned regions (East, West, Central, South) |
| **Products** | Product metadata such as name, category, and sub-category |
| **Product Pricing Tiers** | Segment-based pricing per product across customer types (Consumer, Corporate, Home Office) |

### Data Model Relationships
- `Orders` ↔ `Customers` (via Customer ID)
- `Orders` ↔ `Products` (via Product ID)
- `Customers` ↔ `Locations` (via Location ID)
- `Locations` ↔ `States` (via State ID)
- `Orders` ↔ `Product Pricing Tiers` (via Product ID and Segment)

---

## 📈 Report Pages Overview

The report consists of **multiple interactive pages**, each focusing on a specific business area:

### 1. Sales & Performance Overview
**Purpose:** Understand overall financial health and performance trends

**Key Questions Answered:**
- What is the total sales revenue and profit?
- How are sales and profit trending monthly?
- What is the average discount and profit margin?
- Which customer segments generate the highest revenue?
- What is the average sales value per order?

**Visuals:** KPI cards, trend lines, segment comparison charts, monthly performance graphs

---

### 2. Customer Insights
**Purpose:** Explore customer behavior, value, and segmentation

**Key Questions Answered:**
- Who are the top 10 customers by total sales?
- What is the distribution of customers by segment?
- What is the average sales value per customer?
- How many repeat vs. one-time customers exist?
- Which customer segment generates the most profit?
- What is the customer count by state or region?

**Visuals:** Customer rankings, segment distribution pie charts, customer value analysis, geographic customer maps

---

### 3. Regional & State Insights
**Purpose:** Break down performance by geography

**Key Questions Answered:**
- Which states generate the most revenue?
- Which states are the most profitable?
- What are the sales and profit by region?
- Which cities have the highest number of orders?
- What is the profit margin per state?
- How many unique customers are in each state?

**Visuals:** Filled maps, regional comparisons, state-level metrics tables, city performance rankings

---

### 4. Product & Category Performance
**Purpose:** Dive deep into product sales and category trends

**Key Questions Answered:**
- Which product categories generate the most revenue?
- What are the top 10 best-selling products?
- Which sub-categories have the highest profit margin?
- Which products frequently result in losses?
- How does product performance vary by customer segment?
- Which categories receive the most discounts?

**Visuals:** Category breakdown charts, product rankings, profitability matrices, segment-product heatmaps

---

### 5. Profitability Analysis
**Purpose:** Identify profit drivers and loss areas

**Key Questions Answered:**
- What is the total profit and average profit margin?
- Which orders are most and least profitable?
- Which products are consistently sold at a loss?
- How does the discount rate affect profit?
- What are the profit trends over time?
- Which regions generate the highest profit per order?

**Visuals:** Profit margin trends, discount impact analysis, loss-making product tables, regional profitability comparison

---

### 6. Segment-Level Behavior
**Purpose:** Analyze customer segment purchasing patterns

**Key Questions Answered:**
- What is the total sales per segment?
- How does profit differ by customer segment?
- Which segment makes the most frequent purchases?
- How does discount usage vary by segment?
- What product categories are most purchased by each segment?
- Which segment has the highest average order value?

**Visuals:** Segment comparison dashboards, purchase frequency charts, average order value metrics, category preferences by segment

---

## 🎯 Key Metrics & DAX Measures

The following calculated measures power the analytics:

### Core Metrics

```DAX
Total Sales = SUM(Orders[Sales])
```
Aggregates all sales revenue from orders.

```DAX
Total Profit = SUM(Orders[Profit])
```
Calculates total profit across all transactions.

```DAX
Order Count = DISTINCTCOUNT(Orders[Order ID])
```
Counts the number of unique orders placed.

```DAX
Average Discount = AVERAGE(Orders[Discount])
```
Computes the mean discount rate applied to orders.

```DAX
Customer Count = DISTINCTCOUNT(Customers[Customer ID])
```
Counts the number of unique customers.

```DAX
Profit Margin = DIVIDE([Total Profit], [Total Sales])
```
Calculates profit as a percentage of sales revenue.

### Additional Calculated Measures
- Average Order Value: `DIVIDE([Total Sales], [Order Count])`
- Sales per Customer: `DIVIDE([Total Sales], [Customer Count])`
- Units Sold: `SUM(Orders[Quantity])`
- Revenue Growth %: Year-over-year or month-over-month comparisons
- Profit per Order: `DIVIDE([Total Profit], [Order Count])`

---

## ✨ Features & Interactivity

### Slicers & Filters
The report includes interactive slicers for dynamic filtering:
- **Date Range Slicer:** Filter data by specific time periods
- **Region Slicer:** Focus on specific geographic regions (East, West, Central, South)
- **Segment Slicer:** Filter by customer segment (Consumer, Corporate, Home Office)
- **Category Slicer:** Drill down into specific product categories
- **State Slicer:** Analyze individual state performance

### Interactive Features
- **Tooltips:** Hover over visuals for additional context and detailed metrics
- **Drill-Through:** Right-click on data points to navigate to detailed pages
- **Cross-Filtering:** Clicking on one visual filters related visuals on the page
- **Bookmarks:** Navigate between different views and insights (if implemented)

---

## 🚀 How to Use This Report

### Opening the Report
1. Ensure you have **Power BI Desktop** installed (latest version recommended)
2. Open the file: `Sales Report Updated.pbix`
3. If prompted, configure data source connections

### Navigating the Report
1. Use the **page tabs** at the bottom to switch between different analysis pages
2. Use **slicers** to filter the data by date, region, segment, or category
3. **Click on visuals** to cross-filter and drill down into specific data
4. **Hover over charts** to see detailed tooltips
5. **Right-click** on data points to access drill-through options

### Refreshing Data
1. Click **Home** → **Refresh** to update data from the source
2. Ensure the `Super Store Normalized.xlsx` file is in the correct path
3. Check that all table relationships remain intact after refresh

---

## 🔧 Technical Requirements

### Software
- **Power BI Desktop** (Version 2.0 or higher recommended)
- **Microsoft Excel** (for viewing source data)

### Data Source
- **File:** `Super Store Normalized.xlsx`
- **Format:** Excel workbook with 6 worksheets (Orders, Customers, Locations, States, Products, Product Pricing Tiers)
- **Connection Type:** Excel file connection

### System Requirements
- Windows 10 or later
- Minimum 4GB RAM (8GB recommended)
- 1GB free disk space

---

## 📁 File Structure

```
PowerBI Project/
│
├── Sales Report Updated.pbix          # Main Power BI report file
├── Sales Report Project.pbix          # Earlier version
├── Super Store Normalized.xlsx        # Source data file
├── David_Balogun_Sales_Report_Project.pdf  # Report documentation/screenshots
├── Project Guide...pdf                # Project requirements and guidelines
└── README.md                          # This file
```

---

## 📋 Report Checklist Compliance

This report meets all project requirements:

- ✅ Minimum of 4 report pages built (6 pages included)
- ✅ At least 3-4 questions answered per page
- ✅ Use of different visual types (bar, line, map, matrix, card, pie, etc.)
- ✅ Data model and relationships properly configured
- ✅ DAX measures implemented for key metrics
- ✅ Slicers included for comprehensive filtering
- ✅ All visuals are well-labeled and professionally styled
- ✅ Report tells a coherent data story

---

## 🎨 Design Principles

### Visual Consistency
- Consistent color scheme throughout all pages
- Professional fonts and spacing
- Aligned and grouped visualizations
- Clear section headers and labels

### Data Storytelling
Each page follows a narrative structure:
1. **Context:** KPI cards showing high-level metrics
2. **Trends:** Time-series analysis of key indicators
3. **Breakdown:** Detailed analysis by categories, segments, or regions
4. **Insights:** Highlighting outliers, top performers, and areas of concern

---

## 💡 Key Insights & Use Cases

### For Sales Managers
- Identify top-performing products and categories
- Monitor sales trends and forecast future performance
- Optimize discount strategies based on profit impact

### For Regional Managers
- Compare regional and state-level performance
- Identify growth opportunities in underperforming areas
- Allocate resources based on regional profitability

### For Customer Success Teams
- Understand customer segmentation and behavior
- Identify high-value customers for retention programs
- Analyze customer purchase patterns

### For Product Teams
- Identify best-selling and loss-making products
- Optimize product mix based on profitability
- Understand category performance across segments

---

## 📞 Support & Maintenance

### Data Updates
The report is designed to refresh automatically when connected to the updated Excel file. For regular updates:
1. Update the `Super Store Normalized.xlsx` file with new data
2. Open the Power BI report and click **Refresh**
3. Verify that all visuals update correctly

### Troubleshooting
- **Data not loading:** Check file path to `Super Store Normalized.xlsx`
- **Visuals not updating:** Verify table relationships in the Data Model
- **Performance issues:** Consider implementing aggregations or reducing data volume

### Contact
For questions or issues with this report, please contact the report author.

---

## 📄 License & Attribution

This report was developed as part of the **Microsoft-supported AI Developers Training - Power BI Associate** program.

**Dataset:** Super Store Normalized (training dataset)  
**Author:** David Balogun  
**Created:** November 2024  
**Last Updated:** November 2024

---

## 🔗 Additional Resources

- [Power BI Documentation](https://docs.microsoft.com/power-bi/)
- [DAX Function Reference](https://docs.microsoft.com/dax/)
- [Power BI Community](https://community.powerbi.com/)

---

*This README provides comprehensive documentation for the Super Store Sales Report. For detailed findings and analysis, refer to the accompanying Sales Analysis Report document.*
