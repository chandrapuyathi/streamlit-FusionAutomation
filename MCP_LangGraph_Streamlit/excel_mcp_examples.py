"""
Excel MCP Server - Advanced Examples
Complex usage scenarios and integrations
"""

from excel_mcp_server import ExcelMCPServer
import pandas as pd
import json
from datetime import datetime
from pathlib import Path


# ============================================================================
# EXAMPLE 1: Data Analysis Pipeline
# ============================================================================

def example_data_analysis():
    """
    Example: Read sales data, analyze it, and write results to Excel
    """
    print("\n" + "="*60)
    print("EXAMPLE 1: Data Analysis Pipeline")
    print("="*60)
    
    server = ExcelMCPServer()
    file_path = "sales_analysis.xlsx"
    
    # Step 1: Create sample data
    sample_data = [
        ["Date", "Product", "Quantity", "Price", "Total"],
        ["2024-01-01", "Widget A", 10, 100, "=C2*D2"],
        ["2024-01-02", "Widget B", 5, 200, "=C3*D3"],
        ["2024-01-03", "Widget A", 8, 100, "=C4*D4"],
        ["2024-01-04", "Widget C", 15, 50, "=C5*D5"],
    ]
    
    # Step 2: Write raw data
    server.write_to_sheet(file_path, "Raw Data", "A1:E5", sample_data, new_sheet=True)
    print("✓ Raw data written")
    
    # Step 3: Create summary sheet
    summary_data = [
        ["Product", "Total Quantity", "Total Sales"],
        ["Widget A", "=SUMIF('Raw Data'!B:B,A2,'Raw Data'!C:C)", 
         "=SUMIF('Raw Data'!B:B,A2,'Raw Data'!E:E)"],
        ["Widget B", "=SUMIF('Raw Data'!B:B,A3,'Raw Data'!C:C)",
         "=SUMIF('Raw Data'!B:B,A3,'Raw Data'!E:E)"],
        ["Widget C", "=SUMIF('Raw Data'!B:B,A4,'Raw Data'!C:C)",
         "=SUMIF('Raw Data'!B:B,A4,'Raw Data'!E:E)"],
    ]
    
    server.write_to_sheet(file_path, "Summary", "A1:C4", summary_data, new_sheet=True)
    print("✓ Summary sheet created with formulas")
    
    # Step 4: Format summary sheet
    header_style = [[{
        "font": {"bold": True, "color": "FFFFFF"},
        "fill": {"type": "solid", "color": "0070C0"}
    }] * 3]
    
    server.format_range(file_path, "Summary", "A1:C1", header_style)
    print("✓ Formatting applied")
    
    # Step 5: Create table
    server.create_table(file_path, "Summary", "A1:C4", "SummaryTable")
    print("✓ Table created")
    
    print(f"\nAnalysis complete: {file_path}")


# ============================================================================
# EXAMPLE 2: Dynamic Report Generation
# ============================================================================

def example_dynamic_report():
    """
    Example: Generate a dynamic report with current data
    """
    print("\n" + "="*60)
    print("EXAMPLE 2: Dynamic Report Generation")
    print("="*60)
    
    server = ExcelMCPServer()
    file_path = "dynamic_report.xlsx"
    
    # Generate report with timestamp
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    report_title = [[f"Report Generated: {timestamp}"]]
    
    # Create sections
    sections = [
        ("Overview", [
            ["Metric", "Value"],
            ["Report Date", timestamp],
            ["Data Source", "Sales Database"],
            ["Status", "Complete"],
        ]),
        ("Monthly Data", [
            ["Month", "Revenue", "Growth %"],
            ["January", 50000, "0%"],
            ["February", 55000, "10%"],
            ["March", 60500, "10%"],
        ]),
    ]
    
    current_row = 1
    
    # Write title
    server.write_to_sheet(file_path, "Report", f"A{current_row}", report_title, new_sheet=True)
    current_row += 3
    
    # Write sections
    for section_name, section_data in sections:
        # Section header
        server.write_to_sheet(
            file_path, "Report",
            f"A{current_row}:B{current_row}",
            [[section_name, ""]]
        )
        current_row += 1
        
        # Section data
        num_rows = len(section_data)
        num_cols = len(section_data[0])
        end_col = chr(64 + num_cols)  # Convert to column letter
        
        server.write_to_sheet(
            file_path, "Report",
            f"A{current_row}:{end_col}{current_row + num_rows - 1}",
            section_data
        )
        
        # Format header
        header_style = [[{
            "font": {"bold": True},
            "fill": {"type": "solid", "color": "D3D3D3"}
        }] * num_cols]
        
        server.format_range(
            file_path, "Report",
            f"A{current_row}:{end_col}{current_row}",
            header_style
        )
        
        current_row += num_rows + 2
    
    print(f"Dynamic report created: {file_path}")


# ============================================================================
# EXAMPLE 3: Data Import from Multiple Sheets
# ============================================================================

def example_multi_sheet_merge():
    """
    Example: Merge data from multiple sheets into one summary
    """
    print("\n" + "="*60)
    print("EXAMPLE 3: Multi-Sheet Data Merge")
    print("="*60)
    
    server = ExcelMCPServer()
    file_path = "multi_sheet_merge.xlsx"
    
    # Create multiple sheets with different data
    sheets_data = {
        "Q1": [
            ["Region", "Sales"],
            ["North", 50000],
            ["South", 45000],
            ["East", 55000],
        ],
        "Q2": [
            ["Region", "Sales"],
            ["North", 52000],
            ["South", 48000],
            ["East", 58000],
        ],
        "Q3": [
            ["Region", "Sales"],
            ["North", 55000],
            ["South", 50000],
            ["East", 60000],
        ],
    }
    
    # Write each sheet
    for sheet_name, data in sheets_data.items():
        server.write_to_sheet(
            file_path, sheet_name, "A1:B4", data,
            new_sheet=True
        )
        print(f"✓ Sheet '{sheet_name}' created")
    
    # Create summary sheet
    summary_data = [
        ["Region", "Q1", "Q2", "Q3", "Total", "Average"],
        ["North", 50000, 52000, 55000, "=SUM(B2:D2)", "=AVERAGE(B2:D2)"],
        ["South", 45000, 48000, 50000, "=SUM(B3:D3)", "=AVERAGE(B3:D3)"],
        ["East", 55000, 58000, 60000, "=SUM(B4:D4)", "=AVERAGE(B4:D4)"],
    ]
    
    server.write_to_sheet(
        file_path, "Summary", "A1:F4", summary_data,
        new_sheet=True
    )
    
    # Create table
    server.create_table(file_path, "Summary", "A1:F4", "QuarterlySummary")
    print("✓ Summary sheet created")
    
    print(f"Merge complete: {file_path}")


# ============================================================================
# EXAMPLE 4: Data Validation & Formatting
# ============================================================================

def example_formatted_worksheet():
    """
    Example: Create a properly formatted worksheet with styling
    """
    print("\n" + "="*60)
    print("EXAMPLE 4: Formatted Worksheet")
    print("="*60)
    
    server = ExcelMCPServer()
    file_path = "formatted_worksheet.xlsx"
    
    # Data to write
    data = [
        ["Employee Name", "Department", "Salary", "Bonus %"],
        ["John Smith", "Engineering", 120000, 0.15],
        ["Jane Doe", "Marketing", 95000, 0.10],
        ["Bob Johnson", "Sales", 85000, 0.20],
        ["Alice Brown", "Engineering", 110000, 0.15],
    ]
    
    # Write data
    server.write_to_sheet(file_path, "Employees", "A1:D5", data, new_sheet=True)
    print("✓ Data written")
    
    # Create styling
    # Header style
    header_styles = [[{
        "font": {"bold": True, "color": "FFFFFF", "size": 12},
        "fill": {"type": "solid", "color": "203864"},
    }] * 4]
    
    # Salary style (currency)
    salary_styles = [
        [None, None, {"numFmt": "$#,##0.00"}, {"numFmt": "0.00%"}],
        [None, None, {"numFmt": "$#,##0.00"}, {"numFmt": "0.00%"}],
        [None, None, {"numFmt": "$#,##0.00"}, {"numFmt": "0.00%"}],
        [None, None, {"numFmt": "$#,##0.00"}, {"numFmt": "0.00%"}],
    ]
    
    # Apply header formatting
    server.format_range(file_path, "Employees", "A1:D1", header_styles)
    print("✓ Header formatted")
    
    # Apply data formatting
    server.format_range(file_path, "Employees", "A2:D5", salary_styles)
    print("✓ Data formatted")
    
    # Create table
    server.create_table(file_path, "Employees", "A1:D5", "EmployeeData")
    print("✓ Table created")
    
    print(f"Formatted worksheet complete: {file_path}")


# ============================================================================
# EXAMPLE 5: Backup & Archive
# ============================================================================

def example_backup_strategy():
    """
    Example: Create backup copies with timestamps
    """
    print("\n" + "="*60)
    print("EXAMPLE 5: Backup & Archive Strategy")
    print("="*60)
    
    server = ExcelMCPServer()
    original_file = "original_data.xlsx"
    
    # Create original file
    data = [
        ["ID", "Name", "Value"],
        [1, "Item A", 100],
        [2, "Item B", 200],
    ]
    
    server.write_to_sheet(original_file, "Data", "A1:C3", data, new_sheet=True)
    print(f"✓ Original file created: {original_file}")
    
    # Create timestamped backup
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_file = f"backup_{timestamp}.xlsx"
    
    # Copy sheet to backup
    server.copy_sheet(original_file, "Data", "Data_Backup")
    print(f"✓ Backup sheet created in original file")
    
    print(f"Backup strategy complete")


# ============================================================================
# EXAMPLE 6: Integration with Pandas
# ============================================================================

def example_pandas_integration():
    """
    Example: Read Excel data, process with Pandas, write back results
    """
    print("\n" + "="*60)
    print("EXAMPLE 6: Pandas Integration")
    print("="*60)
    
    server = ExcelMCPServer()
    file_path = "pandas_integration.xlsx"
    
    # Create sample data
    sample_data = [
        ["Date", "Product", "Quantity", "Price"],
        ["2024-01-01", "Widget A", 10, 100],
        ["2024-01-02", "Widget B", 5, 200],
        ["2024-01-03", "Widget A", 8, 100],
        ["2024-01-04", "Widget C", 15, 50],
    ]
    
    # Write to Excel
    server.write_to_sheet(file_path, "Sales", "A1:D5", sample_data, new_sheet=True)
    print("✓ Sample data written to Excel")
    
    # Read from Excel
    result = server.read_sheet(file_path, "Sales")
    if result["status"] == "success":
        # Convert to Pandas DataFrame
        df = pd.DataFrame(result["data"][1:], columns=result["data"][0])
        
        # Convert data types
        df["Quantity"] = pd.to_numeric(df["Quantity"])
        df["Price"] = pd.to_numeric(df["Price"])
        df["Total"] = df["Quantity"] * df["Price"]
        
        print("✓ Data processed with Pandas:")
        print(df)
        
        # Write results back
        results_data = [
            ["Product", "Total Sales"],
            ["Widget A", df[df["Product"] == "Widget A"]["Total"].sum()],
            ["Widget B", df[df["Product"] == "Widget B"]["Total"].sum()],
            ["Widget C", df[df["Product"] == "Widget C"]["Total"].sum()],
        ]
        
        server.write_to_sheet(file_path, "Results", "A1:B4", results_data, new_sheet=True)
        print("✓ Results written back to Excel")


# ============================================================================
# Main
# ============================================================================

def run_all_examples():
    """Run all examples"""
    examples = [
        ("Data Analysis Pipeline", example_data_analysis),
        ("Dynamic Report Generation", example_dynamic_report),
        ("Multi-Sheet Data Merge", example_multi_sheet_merge),
        ("Formatted Worksheet", example_formatted_worksheet),
        ("Backup & Archive Strategy", example_backup_strategy),
        ("Pandas Integration", example_pandas_integration),
    ]
    
    print("\n" + "="*60)
    print("Excel MCP Server - Advanced Examples")
    print("="*60)
    
    for name, func in examples:
        try:
            func()
        except Exception as e:
            print(f"❌ Error in {name}: {str(e)}")
    
    print("\n" + "="*60)
    print("All examples completed!")
    print("="*60)


if __name__ == "__main__":
    run_all_examples()
