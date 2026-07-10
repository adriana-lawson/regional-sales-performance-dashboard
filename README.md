# Regional & Product Sales Performance Dashboard (Excel)

For this project, I built an Excel dashboard analyzing sales performance by region and product category, using Microsoft's official AdventureWorks sample sales data. The goal was to identify which regions and categories are driving the most revenue and profit, using formulas and formatting rather than just reading raw numbers off a spreadsheet.

## The Questions I Set Out to Answer

1. How profitable is each transaction, and which ones fall below a healthy margin?
2. Which regions and product categories generate the most total sales?
3. Can the data be organized so a viewer can quickly spot strong versus weak performance?

## What I Found

Bikes generate the overwhelming majority of sales revenue across every single region, which lines up with AdventureWorks' identity as a bicycle manufacturer. Southwest stands out as the strongest region specifically for bike sales, generating more than double what several other regions bring in. Looking at profit margins at the individual transaction level, most rows cleared a healthy 25% threshold, though a meaningful portion fell into the "Needs Review" range, which the conditional formatting made easy to spot at a glance rather than having to scan every row manually.

## Data Preparation

The original AdventureWorks sales data comes as a detailed, transaction-level table with over 121,000 rows, which is too large to work with cleanly for formula-based analysis. I aggregated it down to a region, category, and month level using Python, producing a clean 1,164-row extract that could actually be explored in Excel without becoming unwieldy. This is the same real underlying Microsoft sales data, just summarized to a more usable reporting level.

## A Real Build Issue Worth Mentioning

While building this, I ran into repeated Excel crashes specifically when trying to create a native PivotTable on this dataset, even after saving properly as a `.xlsx` file and troubleshooting file corruption. Rather than keep fighting a tool-level issue, I rebuilt the same region-by-category summary using SUMIFS formulas instead. This actually ended up being a good example of adapting to a real constraint: the end result (a full sales summary broken out by region and category) is the same, just built through formulas instead of a built-in feature.

## Dashboard Features

- Calculated columns for profit and profit margin percentage on every transaction
- A VLOOKUP-based Product Group classification, pulling category groupings from a separate reference table
- Conditional formatting that visually flags strong versus weak profit margins
- A SUMIFS-based summary table breaking down total sales by region and category

## Tools & Skills Demonstrated

- **Excel formulas:** VLOOKUP, IF, SUMIFS, structured table references
- **Excel Tables:** using structured references for auto-filling formulas across large datasets
- **Conditional formatting:** visual performance flagging
- **Data preparation:** aggregating a large real-world transactional dataset into a clean, analysis-ready extract using Python
- **Problem-solving:** working around a persistent software issue by choosing an equally valid alternative approach

## Project Structure

```
regional-sales-performance-dashboard/
├── data/               # Aggregated AdventureWorks sales extract
├── screenshots/        # Dashboard preview images
├── regional_sales_dashboard.xlsx
└── README.md
```

## Data Source

Sales data adapted from Microsoft's official [AdventureWorks sample dataset](https://github.com/microsoft/powerbi-desktop-samples), a publicly available sample business dataset used for BI and Excel training. The raw transaction-level data was aggregated to a region/category/month level for this analysis.

## What I'd Do Next

I'd like to add a trend view showing how sales for each region change month over month, to see whether the strong regions (like Southwest) are growing, stable, or actually declining over the three fiscal years in the data.
