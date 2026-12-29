# Sales Reporting Automation (VBA)

Portfolio project

## Business question

How can recurring sales-report steps (totals, highlighting, commission, sampling) be automated?

## Tools

Microsoft Excel with VBA macros

## Skills shown

- Recorded and edited VBA macros with keyboard shortcuts.
- Automated column totals and currency formatting.
- Highlighted a region's records with a find loop.
- Calculated commission from totals.
- Sampled every fifth record to a separate sheet with a button-triggered macro.

## Files

- `Sales_Reporting_Automation.xlsm`: the workbook
- `vba/Module1.bas`: macro source code, readable without Excel
- `data/`: every worksheet exported to CSV (calculated values)
- `screenshots/`: previews of key sheets and charts

## Worksheets

- Sales: order-level sales with region, item, units, cost, tax
- Sales Report: report with totals and commission
- Every5: every-fifth-record sample

## Screenshots

![every fifth record sample](screenshots/every_fifth_record_sample.png)

![sales report](screenshots/sales_report.png)


## Notes

- The data is sample data used to demonstrate the analysis.
- Macro-enabled workbooks (.xlsm) need macros enabled in desktop Excel for the macros to run.
- Screenshots were rendered with LibreOffice, which shows placeholder boxes in place of Excel slicers and timelines.

[Back to portfolio](../README.md)
