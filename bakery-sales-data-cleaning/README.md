# Bakery Sales Data Cleaning & Formulas

Portfolio project

## Business question

How can messy customer purchase records be cleaned into usable fields, and how do purchases break down by product category?

## Tools

Microsoft Excel with VBA

## Skills shown

- Split combined address fields into state and ZIP with MID, RIGHT, and LEN.
- Converted text amounts and dates into numbers and dates.
- Used COUNT, COUNTA, COUNTIF, and COUNTIFS for summaries and IF/AND/OR logic for flags.
- Looked up items with INDEX/MATCH and XLOOKUP.
- Added a custom VBA function.

## Files

- `Bakery_Sales_Data_Cleaning.xlsx`: the workbook (saved without macros)
- `vba/Module1.bas`: macro source code, readable without Excel
- `data/`: every worksheet exported to CSV (calculated values)
- `screenshots/`: previews of key sheets and charts

## Worksheets

- Bakery Data: customer records cleaned into separate fields
- Category&Item: item catalog with price, quantity, total sales, stock flags

## Screenshots

![bakery data cleaned](screenshots/bakery_data_cleaned.png)

![category and item summary](screenshots/category_and_item_summary.png)


## Notes

- The data is sample data used to demonstrate the analysis.
- To run the macros, import `vba/Module1.bas` in the Excel VBA editor (Alt+F11, File > Import) and save as a macro-enabled .xlsm.
- Screenshots were rendered with LibreOffice, which shows placeholder boxes in place of Excel slicers and timelines.

[Back to portfolio](../README.md)
