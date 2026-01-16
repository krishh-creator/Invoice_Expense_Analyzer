import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference, LineChart

# Load invoice data
data = pd.read_csv("invoices.csv")

# Find duplicate invoices
duplicate_invoices = data[data.duplicated("Invoice_ID")]

# Find high value expenses (>15000)
high_value_expenses = data[data["Amount"] > 15000]

# Department-wise total expense
department_summary = data.groupby("Department", as_index=False)["Amount"].sum()

# Create Excel report
with pd.ExcelWriter("expense_report.xlsx", engine="openpyxl") as writer:
    duplicate_invoices.to_excel(writer, sheet_name="Duplicate Invoices", index=False)
    high_value_expenses.to_excel(writer, sheet_name="High Value Expenses", index=False)
    department_summary.to_excel(writer, sheet_name="Department Summary", index=False)

# Load workbook to add charts
wb = load_workbook("expense_report.xlsx")

# 1️⃣ Department-wise Bar Chart
ws = wb["Department Summary"]
bar_chart = BarChart()
bar_chart.title = "Department-wise Expenses"
bar_chart.x_axis.title = "Department"
bar_chart.y_axis.title = "Total Amount"
data_ref = Reference(ws, min_col=2, min_row=1, max_row=ws.max_row, max_col=2)
cats_ref = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)
bar_chart.add_data(data_ref, titles_from_data=True)
bar_chart.set_categories(cats_ref)
ws.add_chart(bar_chart, "E2")  # Position on sheet

# 2️⃣ High Value Expenses Line Chart
ws2 = wb["High Value Expenses"]
line_chart = LineChart()
line_chart.title = "High Value Expenses Trend"
line_chart.x_axis.title = "Invoice"
line_chart.y_axis.title = "Amount"
data_ref2 = Reference(ws2, min_col=5, min_row=2, max_row=ws2.max_row)  # Amount column
line_chart.add_data(data_ref2, titles_from_data=False)
ws2.add_chart(line_chart, "G2")  # Position on sheet

wb.save("expense_report.xlsx")
print("Excel report with charts generated successfully!")
