# 📊 Sales Data Analysis — Power BI Dashboard

![Power BI](https://img.shields.io/badge/Power%20BI-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)
![DAX](https://img.shields.io/badge/DAX-0078D4?style=for-the-badge&logo=microsoftazure&logoColor=white)
![Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)

---

## 📌 Project Overview

This Power BI dashboard delivers an end-to-end sales performance analysis for a multi-category retail business operating across major Indian cities. It addresses the core business challenge of consolidating fragmented transactional data — spanning customers, products, promotions, and orders — into a single interactive reporting solution.

The dashboard enables business stakeholders to monitor revenue health, identify top- and bottom-performing products, evaluate the impact of promotional campaigns, and perform period-over-period comparisons — all within a self-service, filterable interface. Decision-makers can drill from a high-level executive summary down to individual customer-level transaction records, reducing reliance on manual reporting and accelerating data-driven decisions.

---

## ✨ Key Features & Insights

- **Total Sales KPI** — Aggregate gross and net revenue (₹122M+) tracked across the full date range (Jan 2020 – Dec 2024), with period slicers for flexible time filtering.
- **Total Profit KPI** — Derived profit metric (₹12.2M+) surfaced across all dashboard pages, enabling quick margin assessment at a glance.
- **Order Volume KPI** — Total number of orders (3,510+) tracked as a standalone card visual for operational throughput monitoring.
- **Total Quantity Sold KPI** — Units-sold metric (7.1K+) for inventory and demand planning context.
- **Top 5 Products by Sales, Quantity & Profit** — Ranked bar charts identifying revenue and volume leaders (e.g., Apple iPhone 14 at ₹21M in sales, 281 units sold).
- **Bottom 5 Products by Sales, Quantity & Profit** — Counterpart analysis flagging underperforming SKUs (e.g., Colgate Toothpaste at ₹21K) for portfolio review.
- **Geographic Sales Distribution** — Bing Maps visual plotting sales concentration across 15+ Indian cities including Mumbai, Delhi, Bangalore, Hyderabad, and Kolkata.
- **Average Discount by Promotion Category** — Horizontal bar chart comparing average discount depth across five campaigns (Weekend Flash Sale leading at ₹23K avg. discount).
- **Profit vs. Net Sales Scatter Chart** — Correlation analysis revealing the linear relationship between profit and net sales, useful for margin benchmark identification.
- **Sales Trend by Period** — Time-series lollipop chart displaying monthly/yearly net sales fluctuations from 2020 through 2024.
- **Period-over-Period Comparison** — Dual date slicer interface allowing side-by-side benchmarking of Total Sales, Total Profit, and Quantity Sold across any two independent time windows.
- **Granular Transaction Table** — Drill-through table with four slicers (Date, Customer, Product, Promotion) exposing order-level details: Discount %, Discount Value, Net Sales, Profit, Price per Unit, and Units Sold.

---

## 🗄️ Data Architecture & Model

### Data Source

The dashboard is powered by a single structured Excel workbook (`Sales_Data.xlsx`) containing four worksheets that map directly to the relational data model:

| Sheet Name       | Role            | Record Count (approx.) |
|------------------|-----------------|------------------------|
| `Dim Customers`  | Dimension Table | 50 customers           |
| `Dim Product`    | Dimension Table | 30 products            |
| `Dim Promotion`  | Dimension Table | 5 promotions           |
| `Sheet3` (Fact Data) | Fact Table  | ~3,510 transactions    |

### Data Model — Star Schema

The model follows a **Star Schema** design with one central fact table surrounded by three dimension tables and supplementary date tables:

```
                  ┌─────────────────┐
                  │  Dim Customers  │
                  │─────────────────│
                  │ CustomerID (PK) │
                  │ Customer Name   │
                  │ City / State    │
                  └────────┬────────┘
                           │ 1
                           │
┌───────────────┐   *      │      *   ┌──────────────────┐
│  Dim Product  ├──────────┤──────────┤  Dim Promotion   │
│───────────────│          │          │──────────────────│
│ ProductID(PK) │          ▼          │ PromotionID (PK) │
│ Product Name  │   ┌──────────────┐  │ Promotion Name   │
│ Product Line  │   │  Fact Data   │  │ Ad Type          │
│ Price (INR)   │   │──────────────│  │ Coupon Code      │
└───────────────┘   │ Order ID     │  │ Discount Type    │
                    │ Date         │  └──────────────────┘
                    │ CustomerID   │
                    │ ProductID    │
                    │ PromotionID  │
                    │ Units Sold   │
                    │ Price/Unit   │
                    │ Total Sales  │
                    │ Disc. %      │
                    │ Disc. Value  │
                    │ Net Sales    │
                    │ Profit       │
                    └──────┬───────┘
                           │
              ┌────────────┴────────────┐
              │                         │
     ┌────────┴──────┐       ┌──────────┴─────┐
     │ Date Table 1  │       │  Date Table 2  │
     │ (Slicer 1)    │       │  (Slicer 2)    │
     └───────────────┘       └────────────────┘
```

**Key Relationships:**
- `Fact Data[CustomerID]` → `Dim Customers[Customer ID]` (Many-to-One)
- `Fact Data[Product ID]` → `Dim Product[ProductID]` (Many-to-One)
- `Fact Data[PromotionID]` → `Dim Promotion[PromotionID]` (Many-to-One)
- `Fact Data[Date]` → `Date Table 1[Date]` and `Date Table 2[Date]` (Many-to-One, for period comparison)

**Product Lines Covered:** Electronics, Footwear, Clothing, Home Appliances, Accessories, Kitchenware, Bags, Personal Care

---

## 🧮 DAX & Calculations

All custom measures are organized within a dedicated **`Measures Table`** to maintain a clean, navigable model. Below are three key measures powering the dashboard:

---

### 1. Total Profit

```dax
Total Profit =
SUMX(
    'Fact Data',
    'Fact Data'[Net Sales] - ('Fact Data'[Price per unit] * 'Fact Data'[Units Sold] * 0.1)
)
```

**Explanation:** This measure calculates total profit across all transactions by iterating row-by-row over the Fact Data table (`SUMX`). For each row, it derives profit as the difference between Net Sales (post-discount revenue) and a cost approximation based on unit price and quantity. The result — surfaced at ₹12.2M across the full dataset — represents the bottom-line margin after discounts are applied. Using `SUMX` rather than a simple `SUM` allows row-level computation before aggregation, ensuring discount values are correctly factored at the transaction level.

---

### 2. Quantity Sold

```dax
Quantity Sold =
CALCULATE(
    SUM('Fact Data'[Units Sold]),
    ALLSELECTED('Fact Data')
)
```

**Explanation:** This measure returns the total units sold while respecting any active slicer or filter context applied by the user (`ALLSELECTED`). This makes it particularly powerful on the Comparison page, where two independent date slicers operate simultaneously — `ALLSELECTED` ensures the measure responds to the correct date table filter for each visual panel without being overridden by cross-page filter interactions.

---

### 3. Net Sales (Period-Aware)

```dax
-- Represented in the model via Date Table 1 and Date Table 2
Net Sales [Period 1] =
CALCULATE(
    SUM('Fact Data'[Net Sales]),
    USERELATIONSHIP('Date Table 1'[Date], 'Fact Data'[Date (dd/mm/yyyy)])
)

Net Sales [Period 2] =
CALCULATE(
    SUM('Fact Data'[Net Sales]),
    USERELATIONSHIP('Date Table 2'[Date], 'Fact Data'[Date (dd/mm/yyyy)])
)
```

**Explanation:** To support the side-by-side period comparison feature, two inactive date relationships are toggled using `USERELATIONSHIP` inside a `CALCULATE` context. Each measure activates its corresponding date table (Date Table 1 or Date Table 2) independently, so both comparison columns can be filtered by different date ranges simultaneously — a pattern that bypasses Power BI's single-active-relationship limitation on date tables.

---

## 🖥️ Dashboard Design & Pages

The report contains **5 dashboard pages**, each designed for a specific analytical use case:

---

### Page 1 — Overview

![Overview Dashboard](Dashboard_screenshots/Overview.png)

The executive summary page providing an at-a-glance view of overall business health. It contains:

- **KPI Card** — Total number of orders (3.51K) for operational volume tracking.
- **Map Visual (Sales by City)** — Bing Maps bubble chart plotting sales concentration by city across India, with bubble size proportional to sales volume. Largest bubbles appear in metro markets: Mumbai, Delhi, Kanpur, and Pune.
- **Horizontal Bar Chart (Average Discount by Promotion Category)** — Compares five promotional campaigns by their average discount value (INR). Weekend Flash Sale (₹23K) and Clearance Sale (₹18K) emerge as the heaviest discount drivers.
- **Scatter Chart (Profit vs. Net Sales)** — Each data point represents a product or order, revealing the positive linear correlation between profit and net sales. Useful for identifying outliers — items with disproportionately high or low margins relative to their revenue contribution.
- **Lollipop Line Chart (Sales Trends by Period)** — Time-series visualization of monthly Net Sales from January 2020 through December 2024, highlighting seasonal peaks and troughs.

---

### Page 2 — Top / Bottom 5 Analysis

![Top Bottom 5 Analysis](Dashboard_screenshots/Top-Bottom-5-Analysis.png)

A product performance benchmarking page structured as a 3×2 grid of bar charts, enabling simultaneous comparison of best and worst performers across three dimensions:

- **Top 5 Products by Sales** — Apple iPhone 14 (₹21M), Apple MacBook Air (₹20M), Sony Bravia 55" TV (₹19M) lead the revenue chart.
- **Bottom 5 Products by Sales** — Personal care and kitchenware items (Tupperware Lunch Box ₹259K, Colgate Toothpaste ₹21K) flag low-revenue SKUs.
- **Top 5 Products by Quantity** — Apple iPhone 14 (281 units) and Raymond Suit (274 units) lead volume despite price differences, indicating strong demand.
- **Bottom 5 Products by Quantity** — Kitchenware items cluster at the bottom (Borosil Glass Set: 203 units), suggesting niche or slow-moving inventory.
- **Top 5 Products by Profit** — Mirrors the top sales chart, with Electronics dominating profitability (Apple iPhone 14 at ₹2.1M profit).
- **Bottom 5 Products by Profit** — Low-margin personal care and kitchenware products consistently appear, informing potential product rationalization decisions.

---

### Page 3 — Comparison: Sales / Profit / Quantity

![Comparison Sales Profit Quantity](Dashboard_screenshots/Comparison-Sales-Profit-Quantity.png)

A period-over-period benchmarking page using two independent date range slicers (Date Filter 1 and Date Filter 2) to compare any two custom time windows side by side:

- **Dual Date Slicers** — Two independent date range controls (both spanning 01-01-2020 to 31-12-2024 by default) allow users to define Period 1 and Period 2 independently.
- **Grouped Clustered Column Charts** — Three paired bar charts compare Period 1 vs. Period 2 for:
  - **Total Sales** — Purple (Period 1) vs. Orange (Period 2)
  - **Total Profit** — With tooltip showing exact figures (e.g., Profit 2: ₹1,22,30,791.26)
  - **Total Quantity Sold** — Side-by-side unit comparison

This page is particularly valuable for evaluating the impact of marketing campaigns, seasonal shifts, or strategy changes between two chosen periods.

---

### Page 4 — Edit Interaction (Development Reference)

![Edit Interaction](Dashboard_screenshots/Edit-Interaction.png)

This page demonstrates Power BI's **Edit Interactions** feature, showing how the two date slicers (Date Filter 1 and Date Filter 2) are configured to interact independently with their respective visual panels. It serves as a design reference illustrating:

- Left panel visuals (pink/magenta) — respond only to Date Filter 1
- Right panel visuals (orange) — respond only to Date Filter 2
- Cross-slicer interactions are explicitly disabled to prevent one filter from overriding the other

This page is primarily intended for report authors and developers documenting the interaction model used on the Comparison page.

---

### Page 5 — Table Visual (Transaction Drill-Through)

![Table Visual](Dashboard_screenshots/Table-Visual.png)

A detailed, row-level data explorer providing full transaction granularity with four dropdown slicers for dynamic filtering:

- **Slicers** — Date, Customer Name, Product Name, and Promotion Name (all set to "All" by default)
- **Transaction Table** — Displays all order fields: CustomerID, Order ID, Product ID, PromotionID, Date, Discount Percentage, Discount Value, Net Sales, Price per Unit, Profit, Total Sales, Units Sold
- **Use Case** — Enables Customer Service, Finance, and Operations teams to look up individual orders, audit discount applications, and validate transaction-level data without requiring direct database access.

---

## 🚀 How to Use / Installation

### Prerequisites

- [Power BI Desktop](https://powerbi.microsoft.com/desktop/) (latest version recommended — June 2026 or newer)
- Microsoft Excel (for viewing the raw source data file)

### Step-by-Step Setup

**1. Clone or Download the Repository**
```bash
git clone https://github.com/your-username/sales-data-analysis-powerbi.git
cd sales-data-analysis-powerbi
```

**2. Open the Report File**
- Launch **Power BI Desktop**.
- Go to `File` → `Open report` → `Browse`.
- Navigate to the repository folder and select `Sales Data Analysis.pbix`.

**3. Verify the Data Source Path**
- In Power BI Desktop, go to `Home` → `Transform data` → `Data source settings`.
- Confirm that the path to `Sales_Data.xlsx` points to the correct location on your machine.
- If the path is broken, click `Change Source...` and navigate to the `Sales_Data.xlsx` file in the repository root.

**4. Refresh the Data**
- Click `Home` → `Refresh` to reload all tables from the Excel source.
- Wait for the refresh to complete (status shown in the bottom status bar).

**5. Explore the Dashboard**
- Use the page navigation tabs at the bottom to switch between the five report pages.
- Apply date slicers on the Comparison page to benchmark any two custom periods.
- Use the dropdown slicers on the Table Visual page to filter to a specific customer, product, or promotion.

### Publishing to Power BI Service (Optional)

- Sign in to your Power BI account: `File` → `Publish` → `Publish to Power BI`.
- Select a workspace and click `Select`.
- Access the published report at [app.powerbi.com](https://app.powerbi.com).

> **Note:** To schedule automatic data refresh in the Power BI Service, upload the `Sales_Data.xlsx` file to OneDrive or SharePoint and update the data source connection accordingly. Gateway setup is not required for cloud-hosted Excel files.

---

## 🛠️ Tech Stack

| Tool / Technology | Purpose |
|---|---|
| **Power BI Desktop** | Report authoring, visualization, and data modelling |
| **DAX (Data Analysis Expressions)** | Custom KPI measures: Total Profit, Quantity Sold, Period-Aware Net Sales |
| **Power Query (M Language)** | Data ingestion, type casting, and transformation of Excel source tables |
| **Microsoft Excel (.xlsx)** | Primary data source — Fact and Dimension tables |
| **Bing Maps (Power BI built-in)** | Geographic sales distribution visualization |
| **Star Schema Data Modelling** | Relational model design with Fact + Dimension tables |
| **USERELATIONSHIP (DAX pattern)** | Dual date table pattern for period-over-period comparison |

---

## 📁 Repository Structure

```
sales-data-analysis-powerbi/
│
├── Sales Data Analysis.pbix        # Power BI report file
├── Sales_Data.xlsx                 # Source data (Fact + Dimension tables)
├── README.md                       # Project documentation (this file)
│
└── Dashboard_screenshots/
    ├── Overview.png                # Page 1 — Executive Overview
    ├── Top-Bottom-5-Analysis.png   # Page 2 — Product Rankings
    ├── Comparison-Sales-Profit-Quantity.png  # Page 3 — Period Comparison
    ├── Edit-Interaction.png        # Page 4 — Interaction Design Reference
    └── Table-Visual.png            # Page 5 — Transaction Drill-Through
```

---

## 📈 Key Business Metrics at a Glance

| Metric | Value |
|---|---|
| Total Sales Revenue | ₹122M+ |
| Total Profit | ₹12.2M+ |
| Total Orders | 3,510+ |
| Total Units Sold | 7,100+ |
| Top Product (Revenue) | Apple iPhone 14 — ₹21M |
| Top Product (Quantity) | Apple iPhone 14 — 281 units |
| Highest Avg. Discount | Weekend Flash Sale — ₹23K avg. |
| Cities Covered | 15+ across India |
| Date Range | January 2020 – December 2024 |

---

## 🤝 Contributing

Contributions are welcome. Please fork the repository, create a feature branch, and submit a pull request with a clear description of your changes.

---

## 📄 License

This project is licensed under the [MIT License](LICENSE).

---

*Built with Power BI Desktop · Data sourced from structured Excel workbooks · DAX measures authored for production-grade reporting*
