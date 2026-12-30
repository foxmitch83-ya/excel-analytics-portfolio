# Mitchel Fox | Data & Business Analytics Portfolio

A collection of portfolio projects in Microsoft Excel covering dashboards, PivotTable analysis, what-if modeling, regression, data cleaning, and VBA automation. Each project folder contains the workbook, a CSV export of every worksheet, screenshots, and a short README describing the business question and the skills shown.

## Projects

### Dashboards

| Project | What it shows | Tools |
|---|---|---|
| [Retail Sales & Inventory Dashboard](retail-sales-inventory-dashboard/) | Revenue, units, and profit margin by store, category, and year | Excel PivotTables, PivotCharts, slicers |
| [Internal Audit Engagement Dashboard](internal-audit-dashboard/) | Engagement timeline, budget vs. actual, risk findings | Excel dashboard, PivotTable, charts |
| [Marketing Campaign Performance Dashboard](marketing-campaign-dashboard/) | Budget vs. spend, duration, team size, open issues | Excel dashboard, PivotTable, slicers, timeline |

### Data analysis

| Project | What it shows | Tools |
|---|---|---|
| [Employee Productivity Pivot Analysis](employee-productivity-analysis/) | Output, hours, bonuses, and absences by department and employee | Excel PivotTables, PivotCharts, slicer |
| [Audit Engagement Pivot Analysis & Automation](audit-engagement-analysis/) | Hours, team size, and duration by client and risk level | Excel PivotTables, drill-down, VBA |
| [Bakery Customer Purchase Analysis](bakery-customer-purchase-analysis/) | Customer and purchase totals by product, year, and size | Excel parsing, COUNTIFS, lookups |
| [Bakery Sales Data Cleaning & Formulas](bakery-sales-data-cleaning/) | Cleaning messy records and category summaries | Excel text/date formulas, lookups, VBA |
| [Planetary Habitability Model](planetary-habitability-model/) | Multi-step model testing habitability conditions for 30 star systems | Excel formulas, structured tables, validation |
| [Planetary Measurements and Classification](planetary-measurements-and-classification/) | Linked stellar and planetary calculations with habitability reference notes, star classes, planet types, and light spectrum | Excel formulas, structured tables, charts, VBA |

### Modeling and forecasting

| Project | What it shows | Tools |
|---|---|---|
| [Coffee Shop Profit What-If Analysis](coffee-shop-profit-what-if-analysis/) | Pricing scenarios, target-profit inputs, optimal product mix | Scenario Manager, Goal Seek, Data Tables, Solver |
| [Brewery Pricing Scenario, Regression & Sales Analysis](brewery-pricing-scenario-analysis/) | Pricing scenarios, regression forecast, sales by product and location | What-if tools, Solver, regression, PivotTables |
| [Coffee Sales vs. Temperature Regression](coffee-sales-temperature-regression/) | Relationship between temperature and coffee sales, with forecasts | Regression, trendlines, form controls |

### Automation

| Project | What it shows | Tools |
|---|---|---|
| [Sales Reporting Automation](sales-reporting-automation/) | Automated totals, highlighting, commission, and sampling | Excel VBA |
| [Mattress Store Commission Automation](mattress-store-commission-automation/) | Commission calculator, totals, and regional views | Excel VBA |

## Skills

- **Excel:** PivotTables, PivotCharts, slicers and timelines, dashboard design, charts, structured tables, data validation, named ranges
- **Formulas:** lookups (INDEX/MATCH, XLOOKUP), COUNTIFS/SUMIFS, nested IF/AND/OR logic, date and text cleaning
- **What-if analysis:** Scenario Manager, Goal Seek, one- and two-variable data tables, Solver
- **Statistics:** linear regression, trendlines, forecasting
- **Automation:** VBA macros for totals, formatting, highlighting, sampling, and custom functions

## Folder layout

```
project-folder/
  README.md          business question, tools, skills, screenshots
  *.xlsx / *.xlsm    the workbook
  data/              every worksheet exported to CSV
  screenshots/       previews of key sheets and charts
  vba/               macro source code (automation projects)
```

## Notes

- All projects use sample data.
- Macro-enabled workbooks (.xlsm) need macros enabled in desktop Excel.
- Screenshots were rendered with LibreOffice, which shows placeholder boxes where Excel draws slicers and timelines.

---

Author: Mitchel Fox
