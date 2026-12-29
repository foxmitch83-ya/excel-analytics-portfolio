# Audit Engagement Pivot Analysis & Automation

Portfolio project

## Business question

How do audit engagements compare by client and risk level in hours worked, team size, and duration, and which engagements are high priority?

## Tools

Microsoft Excel with VBA macros

## Skills shown

- Built three PivotTables (hours by client, team size by client, engagements by risk) with PivotCharts.
- Used PivotTable drill-down to list the detail behind a summary value.
- Wrote a VBA macro that samples every fifth record into a high-priority list.

## Files

- `Audit_Engagement_Pivot_Analysis.xlsm`: the workbook
- `vba/Module1.bas`: macro source code, readable without Excel
- `data/`: every worksheet exported to CSV (calculated values)
- `screenshots/`: previews of key sheets and charts

## Worksheets

- AuditData: client, dates, duration, hours worked, issues found, risk level, team members
- Hours by Client
- Team Size by Client
- Engagements by Risk
- Drill-Down Detail
- High Priority Sheet

## Screenshots

![audit data](screenshots/audit_data.png)

![engagements by risk](screenshots/engagements_by_risk.png)

![team size by client pivot chart](screenshots/team_size_by_client_pivot_chart.png)


## Notes

- The data is sample data used to demonstrate the analysis.
- Macro-enabled workbooks (.xlsm) need macros enabled in desktop Excel for the macros to run.
- Screenshots were rendered with LibreOffice, which shows placeholder boxes in place of Excel slicers and timelines.

[Back to portfolio](../README.md)
