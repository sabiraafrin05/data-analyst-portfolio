# Excel Data Cleaning and Analysis: Sales Data

## Project overview
A practice project where I cleaned and analyzed a sample sales dataset (78 orders, practice data, not real company sales) using Excel. The goal was to find out which products and regions drive sales and whether discounts affect profit.

## Tools used
Microsoft Excel (filters, sorting, Remove Duplicates, TRIM/PROPER, Go To Special, DATEVALUE, Tables, PivotTables)

## Problems found in the raw data
- 3 exact duplicate rows
- Customer names with extra spaces and inconsistent capitalization
- 4 orders with a blank Region
- 3 order dates stored as text instead of real dates

## Cleaning steps
1. Removed duplicate rows using all columns (the same Order ID can repeat for different products, so I did not use Order ID alone). 78 rows became 75.
2. Fixed customer names with =TRIM(PROPER()) and pasted the results as values.
3. Replaced blank regions with "Unknown".
4. Converted text dates to real dates and formatted them as dd-mmm-yyyy.
5. Formatted the data as an Excel Table named SalesData.

## Key findings
1. The Technology category had the highest sales at 20,06,000 INR, more than five times Furniture, the next highest.
2. Among the four named regions, West had the lowest sales at 3,09,030 INR. Another 33,600 INR came from orders with no region recorded.
3. Every order with a discount of 30% or more lost money, so heavy discounts may be eroding profit.

## Recommendation
Review discounts of 30% and above, especially on high-priced items like laptops, since all of those orders were unprofitable. Also make the Region field required at data entry so no orders are missing it.

## Files
- Excel_Practice_Sales_Data.xlsx: cleaned workbook
- Observations file: my written notes
