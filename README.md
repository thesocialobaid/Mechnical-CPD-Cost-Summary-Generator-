# Mechanical CPD Cost Summary Generator

This Python script automates the process of generating a monthly cost summary report from a detailed mechanical parts expenditure file. It reads an Excel file (`Mechnical-CPD.xlsx`), cleans the data, categorizes each expense based on keywords, and then aggregates the costs into a pivot table, saving the result as a new Excel file (`Monthly_Cost_Summary_2025_CPD.xlsx`).

## Features

* **Automated Data Cleaning**: Converts dates, removes formatting artifacts (like commas) from currency fields, and handles missing values.
* **Custom Categorization**: Applies a specific business logic to categorize expenses based on keywords in the item's description.
* **Monthly Aggregation**: Groups all individual expenses into monthly totals per category.
* **Pivot Table Generation**: Creates a clean, wide-format summary table with categories as rows and "Month-Year" as columns.
* **Totals and Sorting**: Automatically calculates a grand total for each category and sorts the list from highest to lowest cost. A sub-total row is also added at the bottom.
* **Error Handling**: Includes checks for common errors like "File Not Found" or "Permission Error" (if the output file is open).

## How It Works

The script follows these steps:

1.  **Load Data**: Reads the `Mechnical-CPD.xlsx` file into a pandas DataFrame.
2.  **Clean and Prepare**:
    * Converts the `Posting Date` column to datetime objects.
    * Creates a new `Month-Year` column (e.g., "2025-01") for grouping.
    * Identifies the cost column `Val.in rep.cur.`, removes any commas, and converts it to a numeric `Value` column, filling any errors with 0.
3.  **Apply Categorization**:
    * The script uses the `get_category` function on the `Material Description` column for each row.
    * If a row is still `Uncategorized`, it re-runs the logic on the `Cost element descr.` column as a fallback.
4.  **Aggregate Data**: Groups the DataFrame by `Category` and `Month-Year` and sums the `Value` for each group.
5.  **Pivot Data**:
    * Restructures the aggregated data into a pivot table.
    * Calculates a `Total (Jan-May 2025)` for each category.
    * Sorts the categories based on this total (descending).
    * Adds a `Sub-Total, Rs.` row at the bottom.
6.  **Save Output**:
    * Saves the final pivot table to `Monthly_Cost_Summary_2025_CPD.xlsx`.
    * Prints a success message and a Markdown version of the summary table to the console.

## Categorization Logic

The `get_category` function assigns a category based on the first matching keyword(s) found in the item's description (case-insensitive):

| Keywords | Category |
| :--- | :--- |
| `grease`, `oil` | `Grease & Oil` |
| `bearing`, `belt` | `Bearings & belts` |
| `pump` | `Pumps` |
| `gearbox`, `chain`, `conveyor` | `Gearbox chains, conveyors, chuks, belts` |
| `cylinder` | `Cylinders (pneumatic & double acting)` |
| `regulator`, `manifold`, `valve`| `Regulators, manifold, jam follower, valves, pipes pusher e.g.` |
| `fabrication` | `Fabrication work from workshop` |
| `mechanical` | `General Mechanical` |
| *None of the above* | `Uncategorized` |

## Requirements

To run this script, you need Python and the following libraries:
* `pandas`
* `numpy`

You can install them using pip:
```bash
pip install pandas numpy openpyxl
