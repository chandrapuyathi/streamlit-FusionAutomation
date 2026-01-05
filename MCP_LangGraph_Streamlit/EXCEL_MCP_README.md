# Excel MCP Server - Documentation

A Python-based Model Context Protocol (MCP) server for reading and writing Microsoft Excel files. This is a Python implementation similar to [negokaz/excel-mcp-server](https://github.com/negokaz/excel-mcp-server).

## Features

- ✅ Read/Write text values and formulas
- ✅ Create new sheets
- ✅ Create and manage Excel tables
- ✅ Copy sheets
- ✅ Format cells and ranges
- ✅ Pagination support for large files
- ✅ Style information (fonts, fills, borders)

## Supported File Formats

- `.xlsx` - Excel Workbook
- `.xlsm` - Excel Macro-enabled Workbook
- `.xltx` - Excel Template
- `.xltm` - Excel Macro-enabled Template

## Installation

### Prerequisites

- Python 3.11+
- openpyxl (for Excel operations)
- mcp (Model Context Protocol SDK)

### Setup

1. **Install dependencies:**
```bash
pip install -r requirements.txt
```

2. **Add to your MCP configuration:**

For Claude Desktop (`~/claude_desktop_config.json`):
```json
{
  "mcpServers": {
    "excel": {
      "command": "python",
      "args": ["path/to/excel_mcp_server.py"]
    }
  }
}
```

## Available Tools

### 1. `excel_describe_sheets`

List all sheet information from an Excel file.

**Arguments:**
- `fileAbsolutePath` (required): Absolute path to the Excel file

**Example:**
```python
result = server.describe_sheets("/path/to/file.xlsx")
# Returns: {
#   "status": "success",
#   "sheets": [
#     {
#       "name": "Sheet1",
#       "dimensions": "A1:Z100",
#       "max_row": 100,
#       "max_column": 26
#     }
#   ]
# }
```

---

### 2. `excel_read_sheet`

Read values from an Excel sheet with optional pagination.

**Arguments:**
- `fileAbsolutePath` (required): Absolute path to the Excel file
- `sheetName` (required): Sheet name in the Excel file
- `range` (optional): Range of cells to read (e.g., "A1:C10"). Defaults to all data
- `showFormula` (optional): Show formula instead of value (default: false)
- `showStyle` (optional): Include style information (default: false)

**Example:**
```python
result = server.read_sheet(
    "/path/to/file.xlsx",
    "Sheet1",
    "A1:D10",
    show_formula=False
)
# Returns: {
#   "status": "success",
#   "data": [
#     ["Header1", "Header2", "Header3", "Header4"],
#     [1, 2, 3, 4],
#     ...
#   ],
#   "range": "A1:D10",
#   "sheet": "Sheet1"
# }
```

---

### 3. `excel_write_to_sheet`

Write values to an Excel sheet.

**Arguments:**
- `fileAbsolutePath` (required): Absolute path to the Excel file
- `sheetName` (required): Sheet name in the Excel file
- `range` (required): Range of cells to write to (e.g., "A1:C10")
- `values` (required): 2D array of values. Formulas should start with "="
- `newSheet` (optional): Create a new sheet if true (default: false)

**Example:**
```python
values = [
    ["Name", "Age", "City"],
    ["John", 30, "New York"],
    ["Jane", 25, "Los Angeles"],
    ["=SUM(B2:B3)", "", ""]
]

result = server.write_to_sheet(
    "/path/to/file.xlsx",
    "Sheet1",
    "A1:C4",
    values,
    new_sheet=False
)
# Returns: {
#   "status": "success",
#   "message": "Data written to Sheet1!A1:C4"
# }
```

---

### 4. `excel_create_table`

Create a formatted table in the Excel sheet.

**Arguments:**
- `fileAbsolutePath` (required): Absolute path to the Excel file
- `sheetName` (required): Sheet name where the table is created
- `range` (required): Range to be a table (e.g., "A1:C10")
- `tableName` (required): Name for the table

**Example:**
```python
result = server.create_table(
    "/path/to/file.xlsx",
    "Sheet1",
    "A1:D10",
    "SalesTable"
)
# Returns: {
#   "status": "success",
#   "message": "Table 'SalesTable' created in Sheet1"
# }
```

---

### 5. `excel_copy_sheet`

Copy an existing sheet to a new sheet.

**Arguments:**
- `fileAbsolutePath` (required): Absolute path to the Excel file
- `srcSheetName` (required): Source sheet name
- `dstSheetName` (required): Destination sheet name

**Example:**
```python
result = server.copy_sheet(
    "/path/to/file.xlsx",
    "Sheet1",
    "Sheet1_Copy"
)
# Returns: {
#   "status": "success",
#   "message": "Sheet copied from 'Sheet1' to 'Sheet1_Copy'"
# }
```

---

### 6. `excel_format_range`

Format cells in the Excel sheet with style information.

**Arguments:**
- `fileAbsolutePath` (required): Absolute path to the Excel file
- `sheetName` (required): Sheet name in the Excel file
- `range` (required): Range of cells to format (e.g., "A1:C3")
- `styles` (required): 2D array of style objects for each cell

**Style Object Properties:**
- `font`: Font styling
  - `bold` (boolean)
  - `italic` (boolean)
  - `size` (number, default: 11)
  - `color` (string, e.g., "FF0000" for red)
- `fill`: Background/fill styling
  - `type` (string, default: "solid")
  - `color` (string, e.g., "FFFF00" for yellow)
- `numFmt`: Number format string (e.g., "$#,##0.00", "0.00%")

**Example:**
```python
styles = [
    [
        {
            "font": {"bold": True, "size": 14, "color": "FFFFFF"},
            "fill": {"type": "solid", "color": "000000"}
        },
        None,
        None
    ],
    [None, None, None],
    [{"numFmt": "$#,##0.00"}, None, None]
]

result = server.format_range(
    "/path/to/file.xlsx",
    "Sheet1",
    "A1:C3",
    styles
)
# Returns: {
#   "status": "success",
#   "message": "Formatting applied to Sheet1!A1:C3"
# }
```

---

## Usage Examples

### Example 1: Create a simple Excel file with data

```python
from excel_mcp_server import ExcelMCPServer

server = ExcelMCPServer()

# Create file and write data
data = [
    ["Product", "Q1", "Q2", "Q3", "Q4"],
    ["Product A", 100, 150, 120, 200],
    ["Product B", 80, 120, 140, 180],
    ["Product C", 60, 90, 100, 110]
]

server.write_to_sheet(
    "sales_report.xlsx",
    "Sales",
    "A1:E4",
    data,
    new_sheet=True
)
```

### Example 2: Read and analyze data

```python
# Read data from sheet
result = server.read_sheet(
    "sales_report.xlsx",
    "Sales",
    "A1:E4"
)

print(result["data"])
```

### Example 3: Create a formatted table

```python
# Create table with formatting
server.write_to_sheet(
    "sales_report.xlsx",
    "Sales",
    "A1:E4",
    data
)

server.create_table(
    "sales_report.xlsx",
    "Sales",
    "A1:E4",
    "SalesData"
)

# Format header row
header_style = [[{
    "font": {"bold": True, "color": "FFFFFF"},
    "fill": {"type": "solid", "color": "0070C0"}
}] * 5]

server.format_range(
    "sales_report.xlsx",
    "Sales",
    "A1:E1",
    header_style
)
```

### Example 4: Copy and modify sheets

```python
# Copy existing sheet
server.copy_sheet(
    "sales_report.xlsx",
    "Sales",
    "Sales_Archive"
)

# Modify the original
new_data = [["Product D", 50, 75, 100, 125]]
server.write_to_sheet(
    "sales_report.xlsx",
    "Sales",
    "A5:E5",
    new_data
)
```

## Integration with LangChain

You can integrate this Excel MCP Server with LangChain:

```python
from langchain_mcp_adapters import MCPToolkit
from langchain.agents import initialize_agent, AgentType

# Initialize MCP toolkit
toolkit = MCPToolkit(server_script_path="path/to/excel_mcp_server.py")
tools = toolkit.get_tools()

# Create an agent
agent = initialize_agent(
    tools,
    llm,
    agent=AgentType.ZERO_SHOT_REACT_DESCRIPTION,
    verbose=True
)

# Use the agent
result = agent.run("Read the sales data from Sheet1 in sales.xlsx")
```

## Integration with Streamlit

Create a Streamlit app to interact with Excel files:

```python
import streamlit as st
from excel_mcp_server import ExcelMCPServer

st.title("Excel File Manager")

server = ExcelMCPServer()

file_path = st.text_input("Excel file path:")

if st.button("Load Sheets"):
    result = server.describe_sheets(file_path)
    if result["status"] == "success":
        sheets = result["sheets"]
        st.write(sheets)

sheet_name = st.selectbox("Select sheet:", [s["name"] for s in sheets])

if st.button("Read Data"):
    result = server.read_sheet(file_path, sheet_name)
    if result["status"] == "success":
        st.dataframe(result["data"])
```

## Error Handling

All tools return a consistent response format:

**Success:**
```json
{
  "status": "success",
  "data": {...},
  "message": "..."
}
```

**Error:**
```json
{
  "status": "error",
  "message": "Error description"
}
```

Always check the `status` field in responses to handle errors appropriately.

## Configuration

Environment variables:

- `EXCEL_MCP_PAGING_CELLS_LIMIT`: Maximum number of cells to read in a single operation (default: 4000)

## Limitations

- Formulas are stored as text strings starting with "="
- Styles are applied but some advanced Excel features may not be fully supported
- Large files (>10MB) may require pagination using the `range` parameter
- Macros are preserved but not executed by the MCP server

## Performance Tips

1. **Use ranges** for large files instead of reading entire sheets
2. **Batch operations** when writing multiple ranges
3. **Create tables** for better performance with filtered/sorted data
4. **Save frequently** when making many changes

## Troubleshooting

### File Not Found
- Ensure the path is absolute and valid
- Check file permissions

### Sheet Not Found
- Use `excel_describe_sheets` to list available sheets
- Verify the exact sheet name (case-sensitive)

### Writing to Protected Sheets
- Currently, the server doesn't support writing to password-protected sheets
- Remove protection before writing

### Memory Issues with Large Files
- Use the `range` parameter to read data in chunks
- Process data in batches rather than all at once

## Contributing

To extend the Excel MCP Server with additional features:

1. Add a new tool method to the `ExcelMCPServer` class
2. Register it in the `list_tools()` method
3. Add the handler in the `call_tool()` method
4. Test thoroughly with sample files

## License

MIT License - See LICENSE file for details

## Resources

- [Model Context Protocol Documentation](https://modelcontextprotocol.io/)
- [OpenPyXL Documentation](https://openpyxl.readthedocs.io/)
- [Original excel-mcp-server](https://github.com/negokaz/excel-mcp-server)
