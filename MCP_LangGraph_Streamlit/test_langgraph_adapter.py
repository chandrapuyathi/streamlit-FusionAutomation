"""
Test script for `langgraph_excel_adapter.py`.
Creates a small Excel file and uses the adapter to describe and read it.
"""
import os
from openpyxl import Workbook
from langgraph_excel_adapter import ExcelMCPAdapter, ExcelTools

os.makedirs("excel_files", exist_ok=True)
file_path = os.path.join("excel_files", "test_adapter.xlsx")

# Create sample workbook
wb = Workbook()
ws = wb.active
ws.title = "Sheet1"
ws.append(["Name", "Age"])  # header
ws.append(["Alice", 30])
ws.append(["Bob", 25])
wb.save(file_path)
wb.close()

print(f"Sample file written: {file_path}")

# Initialize adapter (uses python excel_mcp_call.py wrapper)
adapter = ExcelMCPAdapter()
tools = ExcelTools(adapter)

# Describe sheets
res = tools.describe_sheets(file_path)
print("describe_sheets ->", res)

# Read sheet
res2 = tools.read_sheet(file_path, "Sheet1", "A1:B3")
print("read_sheet ->", res2)

# Write to sheet (append a new row)
write_vals = [["Charlie", 28]]
write_res = tools.write_to_sheet(file_path, "Sheet1", "A4:B4", write_vals)
print("write_to_sheet ->", write_res)

# Read again
res3 = tools.read_sheet(file_path, "Sheet1", "A1:B4")
print("read_sheet after write ->", res3)
