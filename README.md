# Sales Report Generator

A small Python automation tool that reads raw sales data from a CSV file and generates a formatted Excel report with:
- A styled data table (header colors, borders, alignment)
- An auto-calculated `Total` column per item
- A `Grand Total` row using a live Excel formula
- A summary sheet grouping revenue by category
- A bar chart visualizing revenue by category

This project was built as a practical example of Excel automation / report generation — a common task for remote data entry, admin support, and Python automation roles.

## Tech Stack
- Python 3
- pandas (data processing, grouping)
- openpyxl (Excel file creation, styling, charts)

## How to Run

1. Install dependencies:
   ```bash
   pip install pandas openpyxl
   ```

2. Make sure `sales_data.csv` is in the same folder as the script.

3. Run:
   ```bash
   python report_generator.py
   ```

4. Open the generated `sales_report.xlsx` — it will contain two sheets:
   - **Sales Data**: full itemized table with totals
   - **Summary**: revenue grouped by category, with a bar chart

## Input Format (`sales_data.csv`)

| Column      | Description              |
|-------------|--------------------------|
| date        | Sale date                |
| product     | Product name             |
| category    | Product category         |
| quantity    | Units sold                |
| unit_price  | Price per unit (USD)     |

## Possible Extensions
- Support multiple input files (merge monthly reports)
- Export each category summary as a separate sheet
- Email the generated report automatically
- Add date-range filtering
