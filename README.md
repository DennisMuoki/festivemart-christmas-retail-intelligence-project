# FestiveMart Christmas Retail Intelligence Project

[![Power BI](https://img.shields.io/badge/BI%20tool-Microsoft%20Power%20BI-F2C811?logo=powerbi&logoColor=black)](https://powerbi.microsoft.com/)
[![Power Query](https://img.shields.io/badge/Preparation-Power%20Query-742774)](https://learn.microsoft.com/power-query/)
[![DAX](https://img.shields.io/badge/Calculations-DAX-0b7285)](https://learn.microsoft.com/dax/)
[![Retail](https://img.shields.io/badge/Domain-Retail%20intelligence-c05621)](#project-overview)
[![Dashboard](https://img.shields.io/badge/Report-4%20interactive%20pages-6f42c1)](#dashboard)

An end-to-end Power BI project analysing FestiveMart’s 2025 sales data to understand seasonal revenue, customer buying patterns, product demand, store performance, sales channels, order status, and profitability.

The project turns three Excel files into an interactive report with four pages: **Home**, **Overview**, **Products**, and **Details**.

This repository is based on [“Beyond the Christmas Rush: Uncovering Retail Sales and Profit Trends with Power BI”](https://medium.com/@infolinkmuoki/beyond-the-christmas-rush-uncovering-retail-sales-and-profit-trends-with-power-bi-cf0c4606bf20), written by [Dennis Muoki](https://medium.com/@infolinkmuoki).

> **Accuracy note:** The source article publishes the Power BI workflow, screenshots, and documented results. It does not publish the original `.pbix`, the three source workbooks, or full row-level data. The included Excel file is a documentation companion containing only information explicitly published in the article.

## Table of contents

- [Project overview](#project-overview)
- [Objectives](#objectives)
- [Dataset](#dataset)
- [Data cleaning](#data-cleaning)
- [Analysis](#analysis)
- [Pivot Tables](#pivot-tables)
- [Dashboard](#dashboard)
- [Key insights](#key-insights)
- [Recommendations](#recommendations)
- [Tools used](#tools-used)
- [Repository contents](#repository-contents)
- [Conclusion](#conclusion)
- [Source documentation](#source-documentation)

## [![Project overview](https://img.shields.io/badge/01-Project%20overview-c05621)](#project-overview)

FestiveMart is a United States retail organisation selling Christmas decorations, gifts, toys, clothing, food hampers, and other seasonal products.

The project was designed to help management improve:

- Product selection
- Marketing timing
- Inventory planning
- Regional and store decisions
- Profitability
- Understanding of fulfilled, cancelled, and returned orders

The analysis started from business questions rather than from a fixed collection of charts. It asked what revenue was doing, which products generated revenue and demand, which locations sold the most, when customers shopped, how many orders were fulfilled, and which products performed well or poorly.

![FestiveMart project overview](Images/01-project-overview.png)

*FestiveMart project overview from the source article.*

## [![Objectives](https://img.shields.io/badge/02-Objectives-c05621)](#objectives)

The project objectives were to:

- Analyse FestiveMart’s 2025 sales performance.
- Identify revenue and profit trends.
- Understand customer buying patterns.
- Compare product, category, store, state, region, and channel performance.
- Examine order status, including completed, cancelled, and returned orders.
- Identify seasonal demand patterns around November and December.
- Build a report that supports product selection, marketing, inventory planning, and profitability decisions.

## [![Dataset](https://img.shields.io/badge/03-Dataset-c05621)](#dataset)

The project used three Excel files.

### Sales

The transaction table contains:

- Order ID
- Order date
- Product ID
- Store ID
- Quantity
- Unit price
- Unit cost
- Discount
- Sales channel
- Payment method
- Order status

Each row is a product line. An Order ID can appear more than once because a single order can contain several products.

### DimProduct

The product dimension contains:

- Product name
- Category
- Subcategory
- Brand
- Cost
- Price
- Image link

### DimStore

The store dimension contains:

- Store name
- City
- State
- Region
- Store type
- Manager

![Sales data preparation](Images/02-sales-data-preparation.png)

*Sales data preparation screenshot from the source article.*

## [![Data cleaning](https://img.shields.io/badge/04-Data%20cleaning-c05621)](#data-cleaning)

Power Query was used to prepare the sales data.

### Data types and headers

- The first row was promoted to column headers.
- Order dates were assigned date types.
- Quantities were assigned whole-number types.
- Prices and costs were assigned currency types.
- Discounts were assigned percentage types.
- Descriptive fields remained text.

### Duplicate handling

Repeated Order IDs were not treated as duplicates because they can represent legitimate multi-product orders. Instead, all columns were compared so that only fully identical rows were removed.

The prepared Sales table contained **1,404 product lines**.

### Engineered fields

Three columns were added:

- **Gross Revenue:** quantity × unit price
- **Total Cost:** quantity × unit cost
- **Net Revenue:** gross revenue after discount, less total cost

![Power Query model](Images/03-power-query-model.png)

*Power Query modeling screenshot from the source article.*

## [![Analysis](https://img.shields.io/badge/05-Analysis-c05621)](#analysis)

### Factsales model

The `Factsales` table sits at the centre of the model. Product, store, and date tables provide the descriptions used to group and filter the sales numbers.

A date table was created with:

- Year
- Month
- Day name
- Weekday number
- Weekend indicator
- Christmas Season indicator for November and December

A separate `_AllMeasures` table keeps the calculations together. A date parameter allows users to switch the revenue trend between day and month.

### DimDate table

The `DimDate` table was created with DAX using `CALENDAR` from the first order date to the last. `ADDCOLUMNS` was used to add year, month number and name, day of month, day name, and weekday number, with Monday as day one.

The table also distinguishes weekends from weekdays and marks November and December as the Christmas Season.

![DimDate table](Images/04-dimdate-table.png)

*DimDate table screenshot from the source article.*

### DAX measures

The measures cover revenue, cost, profit, orders, quantities, growth, and seasonal performance.

The revenue definition was refined during the project. An early version included cancelled and returned orders and ignored discounts, producing **$161.8K** and overstating what the business had sold. The final measure counts completed orders only after discounts:

```DAX
Total Revenue =
CALCULATE(
    SUMX(
        Factsales,
        Factsales[Quantity]
            * Factsales[UnitPrice]
            * (1 - Factsales[Discount])
    ),
    KEEPFILTERS(Factsales[OrderStatus] = "Completed")
)
```

Cost follows the same completed-order rule:

```DAX
Total Cost =
CALCULATE(
    SUM(Factsales[Total Cost]),
    KEEPFILTERS(Factsales[OrderStatus] = "Completed")
)
```

Christmas revenue is calculated from the main revenue measure:

```DAX
Christmas Revenue =
CALCULATE(
    [Total Revenue],
    DimDate[Is Christmas Season] = "Christmas Season"
)
```

Other documented measures cover total quantity sold, total completed orders, average order value, cancelled orders, profit margin, previous-month revenue, revenue growth, and Christmas revenue contribution.

![Sales model](Images/05-sales-model.png)

*Sales model screenshot from the source article.*

![DAX measures](Images/06-measures.png)

*DAX measures screenshot from the source article.*

## [![Pivot Tables](https://img.shields.io/badge/06-Pivot%20Tables-c05621)](#pivot-tables)

This project was developed in Power BI rather than Excel, so the documented analytical layer uses **DAX measures and Power BI visuals**, not Excel PivotTables. The equivalent reporting structure is:

- `Factsales` as the transaction fact table
- Product, store, and date dimensions for grouping and filtering
- `_AllMeasures` as the dedicated calculation table
- A date parameter to switch revenue trends between day and month
- Power BI visuals driven by measures
- Interactive filters and report pages

This section preserves the requested portfolio structure while accurately describing the source project’s Power BI process.

## [![Dashboard](https://img.shields.io/badge/07-Dashboard-c05621)](#dashboard)

The report contains four pages.

### Home page

The Home page presents:

- Revenue: **$130,040**
- Profit: **$70,283**
- Profit margin: **54.0%**
- Completed orders: **573**
- Units ordered: **4,947**

![Home dashboard](Images/07-home-dashboard.png)

*Home page from the source article.*

### Overview page

The Overview page covers:

- Revenue trend
- States and regions
- Payment methods
- Sales channels
- Store types
- Managers

![Overview dashboard](Images/08-overview-dashboard.png)

*Overview page from the source article.*

### Products page

The Products page focuses on:

- Christmas revenue and profit
- Shopping days
- Order status
- Categories
- Strongest and weakest products

![Products dashboard](Images/09-products-dashboard.png)

*Products page from the source article.*

### Details page

The Details page places revenue, quantity, profit, orders, cost, and margin beside each product.

![Details dashboard](Images/10-details-dashboard.png)

*Details page from the source article.*

## [![Key insights](https://img.shields.io/badge/08-Key%20insights-c05621)](#key-insights)

### Christmas season performance

Christmas season revenue was **$63,723**, or **49%** of the annual total. It produced **$34,309** in profit.

### Monthly revenue trend

Revenue stayed below **$7K** from January to August. It rose to about **$12K** in September, reached about **$15.6K** in October, and reached about **$32K** in both November and December.

![Revenue trend](Images/11-revenue-trend.png)

*Revenue trend from the source article.*

### Shopping days

Saturday was the strongest Christmas shopping day at **$10.8K**, followed by Sunday at **$10.5K**. Friday was lowest at **$6.9K**.

![Seasonal orders](Images/16-seasonal-orders.png)

*Seasonal order pattern from the source article.*

### Regional performance

| Location or region | Documented result |
|---|---:|
| Texas | $25.4K |
| California | $22.1K |
| Florida | $20.0K |
| South | $53.6K, about 41% of revenue |
| West | $29.9K |
| Midwest | Under $14K |
| Northeast | Under $14K |
| Online store | $19.7K, shown separately |

![Regional sales](Images/13-regional-sales.png)

*Regional sales from the source article.*

### Sales channels and payment behaviour

In-store sales represented **62%** of revenue, online sales **22%**, and mobile app sales **16%**.

In-store purchases accounted for about 70% of card revenue. Online and mobile together made up about 80% of PayPal revenue.

![Channel mix](Images/14-channel-mix.png)

*Channel mix from the source article.*

### Managers

Lisa Anderson was the top manager by revenue at **$13.6K**, narrowly ahead of Robert Chen at **$13.3K**. Revenue alone does not measure management performance because location and market size differ.

![Store performance](Images/19-store-performance.png)

*Store and manager performance from the source article.*

### Product and category performance

Electronics led the Christmas categories at **$13.1K**, followed by Toys and Games at **$8.8K** and Food and Hampers at **$7.6K**.

The leading seasonal products were:

| Product | Revenue |
|---|---:|
| Smart Mini Speaker | $5.6K |
| Gourmet Christmas Hamper | $3.6K |
| Fitness Tracker Band | $3.0K |

The Smart Mini Speaker also recorded the highest annual demand at **164 units ordered**.

![Category performance](Images/15-category-performance.png)

*Category performance from the source article.*

![Top products](Images/12-top-products.png)

*Top products from the source article.*

The lowest earners across the year were Snowflake Window Clings Pack, 1000pc Christmas Puzzle, Velvet Christmas Stocking, Reindeer Antler Headband, and Cozy Christmas Socks.

Low revenue does not automatically mean a product should be removed. Cozy Christmas Socks sold 130 units and had a **66.5% margin**, showing why demand, price, and profit need to be considered together.

![Product profitability](Images/18-product-profitability.png)

*Product profitability from the source article.*

### Order status

Of **332 Christmas orders**, 285 were completed, 26 cancelled, and 21 returned. The Christmas completion rate was approximately **86%**. The full-year completion rate was **88%**.

![Order status](Images/17-order-status.png)

*Order status from the source article.*

## [![Recommendations](https://img.shields.io/badge/09-Recommendations-c05621)](#recommendations)

The documented recommendations are:

1. **Prepare inventory early.** Secure best sellers, especially electronics and hampers, before November.
2. **Begin marketing in September.** Sales begin rising then, allowing campaigns to build toward the peak.
3. **Plan around the weekly pattern.** Support busy weekends and test a targeted Friday offer.
4. **Test regional campaigns.** Trial campaigns in the Midwest and Northeast before expanding them.
5. **Review slow sellers.** Test bundles with popular gifts and adjust reorder quantities.
6. **Investigate cancellations and returns.** Capture the reasons behind each status so the business can act on them.
7. **Monitor discounts.** Compare discounted sales with profit to identify worthwhile offers.

## [![Tools used](https://img.shields.io/badge/10-Tools%20used-c05621)](#tools-used)

- Microsoft Power BI
- Power Query
- DAX
- Power BI data modeling
- Excel source files
- Date table design
- DAX measures
- Interactive dashboard design
- GitHub portfolio documentation

## [![Repository contents](https://img.shields.io/badge/11-Repository%20contents-c05621)](#repository-contents)

```text
.
├── Images/
│   ├── 01-project-overview.png
│   ├── 02-sales-data-preparation.png
│   ├── 03-power-query-model.png
│   ├── 04-dimdate-table.png
│   ├── 05-sales-model.png
│   ├── 06-measures.png
│   ├── 07-home-dashboard.png
│   ├── 08-overview-dashboard.png
│   ├── 09-products-dashboard.png
│   ├── 10-details-dashboard.png
│   ├── 11-revenue-trend.png
│   ├── 12-top-products.png
│   ├── 13-regional-sales.png
│   ├── 14-channel-mix.png
│   ├── 15-category-performance.png
│   ├── 16-seasonal-orders.png
│   ├── 17-order-status.png
│   ├── 18-product-profitability.png
│   └── 19-store-performance.png
├── FestiveMart_Christmas_Retail_Intelligence_Project.xlsx
├── ATTRIBUTION.md
└── README.md
```

The Excel companion contains documentation sheets for the published KPIs, seasonal revenue, regional performance, channel mix, product findings, order status, Power BI process, and source attribution. It does not recreate the unpublished source workbooks, PBIX, or product-line rows.

## [![Conclusion](https://img.shields.io/badge/12-Conclusion-c05621)](#conclusion)

This project shows how Power Query, a dimensional model, a date table, DAX measures, and interactive Power BI pages can turn three Excel files into a retail intelligence report.

The documented results show that Christmas is central to FestiveMart’s year, with revenue building from September and peaking in November and December. They also show why revenue must be reviewed alongside profit, demand, order status, store performance, region, channel, and discount behaviour.

The analysis covers one year, so it cannot establish whether the seasonal pattern repeats. Profit reflects product costs and discounts, not rent, wages, or delivery. Units ordered include cancelled and returned orders.

## [![Source documentation](https://img.shields.io/badge/Source-documentation-8b5cf6)](#source-documentation)

- [Original Christmas retail article](https://medium.com/@infolinkmuoki/beyond-the-christmas-rush-uncovering-retail-sales-and-profit-trends-with-power-bi-cf0c4606bf20)
- [Dennis Muoki on Medium](https://medium.com/@infolinkmuoki)

The second URL supplied with the request is a separate UK Rail Power BI article and is not used in this repository, so the project remains scoped to FestiveMart retail intelligence. The screenshots in `Images/` were downloaded from the image URLs embedded in the Christmas retail article. See [`ATTRIBUTION.md`](ATTRIBUTION.md) for the exact source mapping.
