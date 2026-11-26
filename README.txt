SALES DATA ANALYSIS — PYTHON, NUMPY, PANDAS, MATPLOTLIB, EXCEL

1. Install Python.
2. In this folder run: python -m pip install -r requirements.txt
3. Run: python sales_analysis.py

Outputs: sales_analysis_report.xlsx (cleaned data and summary sheets),
monthly_revenue.png, and product_revenue.png.

To create a real Excel PivotTable: open the workbook in Excel, select a cell
in Cleaned Data, choose Insert > PivotTable, put month or product in Rows,
and revenue in Values (Sum). The Python script exports summary tables; it
does not create a native PivotTable object automatically.
