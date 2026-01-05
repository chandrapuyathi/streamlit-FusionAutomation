# Excel MCP Server - Quick Reference

## Installation

```bash
pip install -r requirements.txt
```

## Launch Options

### Web UI
```bash
streamlit run streamlit_excel_mcp.py
```

### Python Script
```python
from excel_mcp_server import ExcelMCPServer
server = ExcelMCPServer()
```

### MCP Integration
```json
{
  "mcpServers": {
    "excel": {
      "command": "python",
      "args": ["excel_mcp_server.py"]
    }
  }
}
```

---

## Core Operations

### 1. Read Data
```python
result = server.read_sheet(
    "file.xlsx",           # File path
    "Sheet1",              # Sheet name
    "A1:D10",              # Range (optional)
    show_formula=False,    # Optional
    show_style=False       # Optional
)
data = result["data"]
```

### 2. Write Data
```python
server.write_to_sheet(
    "file.xlsx",                      # File path
    "Sheet1",                          # Sheet name
    "A1:C3",                           # Range
    [["A", "B"], [1, 2]],             # 2D array
    new_sheet=False                   # Create new sheet
)
```

### 3. Create Table
```python
server.create_table(
    "file.xlsx",     # File path
    "Sheet1",        # Sheet name
    "A1:C10",        # Range
    "MyTable"        # Table name
)
```

### 4. Copy Sheet
```python
server.copy_sheet(
    "file.xlsx",      # File path
    "Sheet1",         # Source sheet
    "Sheet1_Copy"     # New sheet name
)
```

### 5. Format Cells
```python
styles = [[
    {
        "font": {"bold": True, "color": "FFFFFF"},
        "fill": {"type": "solid", "color": "0070C0"},
        "numFmt": "$#,##0.00"
    },
    None,
    None
]]

server.format_range(
    "file.xlsx",   # File path
    "Sheet1",      # Sheet name
    "A1:C1",       # Range
    styles         # Style objects
)
```

### 6. List Sheets
```python
result = server.describe_sheets("file.xlsx")
sheets = result["sheets"]
# [{"name": "Sheet1", "max_row": 100, "max_column": 26}]
```

---

## Common Patterns

### Create New File with Headers
```python
headers = [["Name", "Age", "City"]]
server.write_to_sheet(
    "new_file.xlsx",
    "Sheet1",
    "A1:C1",
    headers,
    new_sheet=True
)
```

### Add Data Below Headers
```python
data = [
    ["John", 30, "NYC"],
    ["Jane", 25, "LA"]
]
server.write_to_sheet(
    "new_file.xlsx",
    "Sheet1",
    "A2:C3",
    data
)
```

### Write Formulas
```python
formulas = [
    ["Product", "Price", "Qty", "Total"],
    ["A", 10, 5, "=B2*C2"],
    ["B", 20, 3, "=B3*C3"]
]
server.write_to_sheet("file.xlsx", "Sheet1", "A1:D3", formulas)
```

### Format Currency
```python
styles = [[
    None, None,  # First two columns
    {"numFmt": "$#,##0.00"},  # Currency
    None
]]
server.format_range("file.xlsx", "Sheet1", "A1:D5", styles)
```

### Format Percentage
```python
styles = [[{"numFmt": "0.00%"}]]
server.format_range("file.xlsx", "Sheet1", "A1", styles)
```

### Format Date
```python
styles = [[{"numFmt": "mm/dd/yyyy"}]]
server.format_range("file.xlsx", "Sheet1", "A1", styles)
```

### Bold Header Row
```python
header_styles = [[{
    "font": {"bold": True}
}] * 4]  # 4 columns
server.format_range("file.xlsx", "Sheet1", "A1:D1", header_styles)
```

### Colored Header
```python
header_styles = [[{
    "font": {"bold": True, "color": "FFFFFF"},
    "fill": {"type": "solid", "color": "0070C0"}
}] * 4]
server.format_range("file.xlsx", "Sheet1", "A1:D1", header_styles)
```

---

## Response Format

### Success
```json
{
  "status": "success",
  "data": [...],
  "message": "..."
}
```

### Error
```json
{
  "status": "error",
  "message": "Error description"
}
```

---

## File Paths

✅ Correct:
```python
"C:\\Users\\admin\\file.xlsx"
r"C:\Users\admin\file.xlsx"
```

❌ Incorrect:
```python
"file.xlsx"              # Relative path
"~/file.xlsx"           # Home directory
```

---

## Sheet Names

✅ Rules:
- Case-sensitive: `"Sheet1"` ≠ `"sheet1"`
- No leading/trailing spaces
- Use exact name from `describe_sheets()`

❌ Common Mistakes:
```python
"Sheet1 "   # Trailing space
" Sheet1"   # Leading space
"sheet1"    # Wrong case
```

---

## Data Format

### 2D Arrays
```python
[
    ["Header1", "Header2"],      # Row 1
    [1, 2],                       # Row 2
    [3, 4],                       # Row 3
]
```

### Range Notation
```python
"A1:C3"     # Columns A-C, Rows 1-3
"A:A"       # Entire column A
"1:1"       # Entire row 1
"A1"        # Single cell
```

---

## Colors (Hex Format)

```python
"000000"  # Black
"FFFFFF"  # White
"FF0000"  # Red
"00FF00"  # Green
"0000FF"  # Blue
"FFFF00"  # Yellow
"0070C0"  # Excel Blue
"D3D3D3"  # Light Gray
```

---

## Number Formats

```python
"$#,##0.00"      # Currency
"0.00%"          # Percentage
"0"              # Integer
"0.00"           # Decimal (2 places)
"mm/dd/yyyy"     # Date
"hh:mm:ss"       # Time
"#,##0"          # Thousands separator
"0.00E+00"       # Scientific notation
```

---

## Examples Directory

Run all examples:
```bash
python excel_mcp_examples.py
```

Individual examples in code:
```python
from excel_mcp_examples import (
    example_data_analysis,
    example_dynamic_report,
    example_multi_sheet_merge,
    example_formatted_worksheet,
    example_backup_strategy,
    example_pandas_integration
)

example_data_analysis()
```

---

## Troubleshooting

| Issue | Solution |
|-------|----------|
| File not found | Use absolute path |
| Sheet not found | Run `describe_sheets()` to verify |
| Data not saved | File path must be correct |
| Format not applied | Check style object structure |
| Large file slow | Use range parameter |

---

## Performance Tips

✅ **DO:**
- Use specific ranges for large files
- Batch multiple operations
- Create tables for filtering
- Close files when done

❌ **DON'T:**
- Read entire large files at once
- Write cell-by-cell in loops
- Create many temporary sheets
- Keep files open unnecessarily

---

## Resources

| Resource | Location |
|----------|----------|
| Full Docs | `EXCEL_MCP_README.md` |
| Quick Start | `GETTING_STARTED.md` |
| Examples | `excel_mcp_examples.py` |
| Web UI | `streamlit_excel_mcp.py` |
| Main Server | `excel_mcp_server.py` |

---

## One-Liners

```python
# Read all data
data = server.read_sheet("f.xlsx", "Sheet1")["data"]

# Write simple data
server.write_to_sheet("f.xlsx", "S1", "A1:B2", [["A","B"],[1,2]])

# Create table
server.create_table("f.xlsx", "S1", "A1:C10", "T")

# Copy sheet
server.copy_sheet("f.xlsx", "S1", "S2")

# List sheets
sheets = server.describe_sheets("f.xlsx")["sheets"]

# Format bold
server.format_range("f.xlsx", "S1", "A1", [[{"font": {"bold": True}}]])
```

---

## Integration Checklist

- [ ] Install dependencies: `pip install -r requirements.txt`
- [ ] Try web UI: `streamlit run streamlit_excel_mcp.py`
- [ ] Run examples: `python excel_mcp_examples.py`
- [ ] Test basic operations
- [ ] Read full documentation
- [ ] Integrate into your project
- [ ] Configure MCP (if using with Claude)

---

## Next Steps

1. **Start with Web UI** → Explore features visually
2. **Review Examples** → Understand patterns
3. **Read Full Docs** → Deep dive into details
4. **Build Something** → Create your use case
5. **Integrate** → Connect to your systems

**Happy automating! 🎉**
