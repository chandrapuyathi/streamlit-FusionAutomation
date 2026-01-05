# Excel MCP Server - Getting Started Guide

## Quick Start

### 1. Installation

```bash
# Navigate to your project directory
cd "c:\Users\admin\Documents\Visual Studio Projects\MCP_LangGraph_Streamlit"

# Install dependencies
pip install -r requirements.txt
```

### 2. Basic Usage

#### Option A: Direct Python Usage

```python
from excel_mcp_server import ExcelMCPServer

# Create server instance
server = ExcelMCPServer()

# Create a new Excel file with data
file_path = "my_data.xlsx"
data = [
    ["Product", "Q1 Sales", "Q2 Sales"],
    ["Widget A", 1000, 1500],
    ["Widget B", 800, 1200],
]

# Write data to sheet
result = server.write_to_sheet(
    file_path,
    "Sales",
    "A1:C3",
    data,
    new_sheet=True
)

print(result)  # {'status': 'success', 'message': '...'}

# Read data back
result = server.read_sheet(file_path, "Sales")
print(result["data"])
```

#### Option B: Streamlit Web Interface

Run the interactive Streamlit app:

```bash
streamlit run streamlit_excel_mcp.py
```

Then open your browser to `http://localhost:8501`

#### Option C: MCP Integration

Configure for Claude or other MCP clients:

```json
{
  "mcpServers": {
    "excel": {
      "command": "python",
      "args": [
        "path/to/excel_mcp_server.py"
      ]
    }
  }
}
```

### 3. Common Tasks

#### Read all data from a sheet
```python
result = server.read_sheet("file.xlsx", "Sheet1")
data = result["data"]
```

#### Read a specific range
```python
result = server.read_sheet("file.xlsx", "Sheet1", "A1:D10")
```

#### Write formulas
```python
data = [
    ["Product", "Price", "Quantity", "Total"],
    ["A", 10, 5, "=B2*C2"],
    ["B", 20, 3, "=B3*C3"],
]
server.write_to_sheet("file.xlsx", "Sales", "A1:D3", data)
```

#### Create a formatted table
```python
# First write the data
server.write_to_sheet("file.xlsx", "Data", "A1:C4", data)

# Then create a table
server.create_table("file.xlsx", "Data", "A1:C4", "DataTable")

# Format the header row
styles = [[{
    "font": {"bold": True, "color": "FFFFFF"},
    "fill": {"type": "solid", "color": "0070C0"}
}] * 3]

server.format_range("file.xlsx", "Data", "A1:C1", styles)
```

#### List all sheets in a file
```python
result = server.describe_sheets("file.xlsx")
if result["status"] == "success":
    for sheet in result["sheets"]:
        print(f"Sheet: {sheet['name']}, Rows: {sheet['max_row']}")
```

#### Copy a sheet
```python
server.copy_sheet("file.xlsx", "Sheet1", "Sheet1_Backup")
```

---

## File Structure

```
excel_mcp_server.py          # Main MCP server implementation
excel_mcp_client.py          # Client library (for future development)
streamlit_excel_mcp.py       # Web UI application
EXCEL_MCP_README.md          # Complete documentation
GETTING_STARTED.md           # This file
requirements.txt             # Python dependencies
```

---

## Examples

### Example 1: Create a Sales Report

```python
from excel_mcp_server import ExcelMCPServer

server = ExcelMCPServer()
file_path = "sales_report.xlsx"

# Create header
header = [["Sales Report", "", "", ""]]
server.write_to_sheet(file_path, "Report", "A1:D1", header, new_sheet=True)

# Add data
sales_data = [
    ["Month", "Product A", "Product B", "Total"],
    ["January", 5000, 3000, "=B2+C2"],
    ["February", 6000, 3500, "=B3+C3"],
    ["March", 5500, 4000, "=B4+C4"],
]
server.write_to_sheet(file_path, "Report", "A2:D5", sales_data)

# Create table
server.create_table(file_path, "Report", "A2:D5", "SalesData")

# Format header
header_style = [[{
    "font": {"bold": True, "size": 12, "color": "FFFFFF"},
    "fill": {"type": "solid", "color": "4472C4"}
}] * 4]
server.format_range(file_path, "Report", "A2:D2", header_style)

print(f"Report created: {file_path}")
```

### Example 2: Read and Process Data

```python
from excel_mcp_server import ExcelMCPServer
import pandas as pd

server = ExcelMCPServer()

# Read data
result = server.read_sheet("data.xlsx", "Sheet1", "A1:D100")

if result["status"] == "success":
    # Convert to pandas DataFrame
    df = pd.DataFrame(
        result["data"][1:],  # Skip header
        columns=result["data"][0]
    )
    
    # Process data
    print(df.describe())
    
    # Write results to new sheet
    summary = [
        ["Metric", "Value"],
        ["Count", len(df)],
        ["Mean", df["values"].mean() if "values" in df else "N/A"],
    ]
    
    server.write_to_sheet(
        "data.xlsx",
        "Summary",
        "A1:B3",
        summary,
        new_sheet=True
    )
```

### Example 3: Integration with LangChain

```python
from excel_mcp_server import ExcelMCPServer
from langchain.agents import tool

server = ExcelMCPServer()

@tool
def read_excel_sheet(file_path: str, sheet_name: str) -> str:
    """Read data from an Excel sheet."""
    result = server.read_sheet(file_path, sheet_name)
    if result["status"] == "success":
        return str(result["data"])
    return f"Error: {result.get('message')}"

@tool
def write_excel_data(file_path: str, sheet_name: str, data: list) -> str:
    """Write data to an Excel sheet."""
    result = server.write_to_sheet(file_path, sheet_name, "A1", data)
    return result.get("message", "Written")

# Use with LangChain agent
tools = [read_excel_sheet, write_excel_data]
```

---

## Troubleshooting

### Error: "File not found"
- Ensure the file path is absolute (not relative)
- Check that the file exists and you have read/write permissions
- Example: `C:\Users\YourName\Documents\file.xlsx`

### Error: "Sheet not found"
- Use `describe_sheets()` to list available sheets
- Sheet names are case-sensitive
- Check for leading/trailing spaces in sheet names

### Data not appearing in Excel
- Save the file (write operations don't auto-save in some cases)
- Ensure the range is correct (e.g., "A1:C3" for 3x3 data)
- Check file permissions

### Large file performance issues
- Use the `range` parameter to read data in chunks
- Process data in batches rather than loading everything at once
- Close Excel if the file is open in the desktop application

---

## Performance Tips

1. **For large files**: Use specific ranges instead of reading all data
   ```python
   server.read_sheet(file_path, "Sheet1", "A1:Z1000")
   ```

2. **Batch operations**: Write multiple ranges together
   ```python
   server.write_to_sheet(file_path, "Sheet1", "A1:C10", data1)
   server.write_to_sheet(file_path, "Sheet1", "A12:C20", data2)
   ```

3. **Use tables for filtering**: Tables have built-in filter dropdowns
   ```python
   server.create_table(file_path, "Sheet1", "A1:D100", "MyTable")
   ```

---

## API Reference Summary

| Tool | Purpose |
|------|---------|
| `excel_describe_sheets` | List all sheets in a file |
| `excel_read_sheet` | Read data from a sheet |
| `excel_write_to_sheet` | Write data to a sheet |
| `excel_create_table` | Create a formatted table |
| `excel_copy_sheet` | Copy a sheet |
| `excel_format_range` | Format cells with styles |

---

## Next Steps

1. **Try the examples**: Run the code samples above
2. **Explore Streamlit UI**: Launch the web interface to test features
3. **Integrate with LangChain**: Use as a tool for AI agents
4. **Customize**: Extend with additional features as needed

---

## Support & Resources

- [Excel MCP README](EXCEL_MCP_README.md) - Full documentation
- [OpenPyXL Docs](https://openpyxl.readthedocs.io/)
- [MCP Protocol](https://modelcontextprotocol.io/)
- [Original Project](https://github.com/negokaz/excel-mcp-server)

---

**Happy Excel automating! 📊**
