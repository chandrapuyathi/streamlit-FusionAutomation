# Excel MCP Server - Claude Desktop Integration

## Setup Guide for Claude Desktop

This guide explains how to integrate the Excel MCP Server with Claude Desktop for seamless AI-powered Excel operations.

## Prerequisites

1. Claude Desktop installed
2. Python 3.11+ installed
3. Excel MCP Server files in your project directory
4. Dependencies installed: `pip install -r requirements.txt`

## Configuration

### Step 1: Locate Claude Desktop Config

**Windows:**
```
%APPDATA%\Claude\claude_desktop_config.json
```

Or use this path in file explorer:
```
C:\Users\{YourUsername}\AppData\Roaming\Claude\claude_desktop_config.json
```

**macOS:**
```
~/Library/Application Support/Claude/claude_desktop_config.json
```

**Linux:**
```
~/.config/Claude/claude_desktop_config.json
```

### Step 2: Edit Configuration

Open `claude_desktop_config.json` in a text editor and add the Excel server:

```json
{
  "mcpServers": {
    "excel": {
      "command": "python",
      "args": [
        "-m",
        "mcp.server",
        "c:\\Users\\admin\\Documents\\Visual Studio Projects\\MCP_LangGraph_Streamlit\\excel_mcp_server.py"
      ]
    }
  }
}
```

**Or simpler approach:**

```json
{
  "mcpServers": {
    "excel": {
      "command": "python",
      "args": [
        "C:\\Users\\admin\\Documents\\Visual Studio Projects\\MCP_LangGraph_Streamlit\\excel_mcp_server.py"
      ]
    }
  }
}
```

### Step 3: Restart Claude Desktop

Close and reopen Claude Desktop to load the new configuration.

### Step 4: Verify Integration

In Claude Desktop, you should see a hammer icon 🔨 with "Tools" showing the Excel tools are available.

---

## Usage Examples in Claude

### Example 1: Create an Excel File

```
I need to create an Excel file called "sales_report.xlsx" with the following data:
- Column A: Product names (Widget A, Widget B, Widget C)
- Column B: Q1 Sales (1000, 1500, 800)
- Column C: Q2 Sales (1200, 1600, 900)

Create the file with headers and format the headers in bold with a blue background.
```

Claude will:
1. Write the data using `excel_write_to_sheet`
2. Create a formatted header using `excel_format_range`
3. Create a table using `excel_create_table`

### Example 2: Read and Analyze

```
Read the data from "sales_report.xlsx" in Sheet1 and tell me:
1. The total sales for each product
2. Which product had the highest growth
3. Create a summary sheet with this analysis
```

Claude will:
1. Use `excel_read_sheet` to get the data
2. Analyze the values
3. Use `excel_write_to_sheet` to create summary sheet

### Example 3: Multi-Sheet Operations

```
I have a file "quarterly_data.xlsx" with sheets "Q1", "Q2", and "Q3".
Create a "Summary" sheet that shows:
- Products in column A
- Total sales across all quarters in column B
- Use formulas to sum the quarterly data

Also create a backup by copying the Summary sheet.
```

Claude will:
1. Read data from each quarter sheet
2. Write formulas to the Summary sheet
3. Copy the Summary sheet for backup

### Example 4: Dynamic Report

```
Generate a professional report in "report.xlsx" with:
1. Title and timestamp
2. A section for Q1 data with headers and formatting
3. A section for Q2 data with headers and formatting
4. A summary table at the bottom

Make it look professional with proper formatting.
```

Claude will:
1. Create sections with `excel_write_to_sheet`
2. Apply professional formatting with `excel_format_range`
3. Create tables with `excel_create_table`

---

## Full Configuration Example

Here's a complete `claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "excel": {
      "command": "python",
      "args": [
        "C:\\Users\\admin\\Documents\\Visual Studio Projects\\MCP_LangGraph_Streamlit\\excel_mcp_server.py"
      ]
    }
  }
}
```

**For multiple MCP servers:**

```json
{
  "mcpServers": {
    "excel": {
      "command": "python",
      "args": [
        "C:\\Users\\admin\\Documents\\Visual Studio Projects\\MCP_LangGraph_Streamlit\\excel_mcp_server.py"
      ]
    },
    "filesystem": {
      "command": "npx",
      "args": [
        "-y",
        "@modelcontextprotocol/server-filesystem",
        "C:\\Users\\admin\\Documents"
      ]
    }
  }
}
```

---

## Advanced Configuration

### Environment Variables

```json
{
  "mcpServers": {
    "excel": {
      "command": "python",
      "args": [
        "excel_mcp_server.py"
      ],
      "env": {
        "EXCEL_MCP_PAGING_CELLS_LIMIT": "5000",
        "PYTHONPATH": "C:\\path\\to\\project"
      }
    }
  }
}
```

### Working Directory

```json
{
  "mcpServers": {
    "excel": {
      "command": "python",
      "args": [
        "excel_mcp_server.py"
      ],
      "cwd": "C:\\Users\\admin\\Documents\\Visual Studio Projects\\MCP_LangGraph_Streamlit"
    }
  }
}
```

---

## Troubleshooting

### Issue: Excel tools not showing in Claude

**Solution:**
1. Check JSON syntax is valid
2. Verify file path is correct and absolute
3. Restart Claude Desktop completely
4. Check Claude Desktop logs

### Issue: "Command not found"

**Solution:**
1. Ensure Python is in PATH: `python --version`
2. Use absolute path to Python: `C:\\Users\\admin\\AppData\\Local\\Programs\\Python\\Python311\\python.exe`
3. Use `python -m` prefix

### Issue: Import errors

**Solution:**
1. Install dependencies: `pip install -r requirements.txt`
2. Check Python environment is correct
3. Verify file paths in config

### Issue: Permission denied

**Solution:**
1. Run Claude Desktop as administrator
2. Check file permissions
3. Ensure Excel files aren't locked by another process

---

## Validation Checklist

- [ ] Config file is valid JSON
- [ ] File paths are absolute (not relative)
- [ ] Python is installed and in PATH
- [ ] Dependencies are installed: `pip install -r requirements.txt`
- [ ] Excel MCP Server file exists at specified path
- [ ] Claude Desktop is restarted after config change
- [ ] Tools appear in Claude interface

---

## Testing Your Setup

### Test 1: Verify Tools Available

Ask Claude:
```
What Excel tools do I have available?
```

Claude should list the 6 tools (describe_sheets, read_sheet, write_to_sheet, etc.)

### Test 2: Create a File

Ask Claude:
```
Create an Excel file at C:\temp\test.xlsx with some sample data
```

Check that the file was created.

### Test 3: Read Data

Ask Claude:
```
Read the data from C:\temp\test.xlsx and summarize it
```

Verify the data is read correctly.

### Test 4: Complex Operation

Ask Claude:
```
Create a professional monthly report in C:\temp\report.xlsx with headers, sample data, and formatting
```

Check that the file has proper formatting.

---

## Common Prompts

### Create a Budget Template
```
Create a personal budget Excel file with categories for:
- Income sources
- Fixed expenses
- Variable expenses
- Savings goals

Include formulas to calculate totals and percentages. Format it professionally.
```

### Analyze Sales Data
```
I have sales data in C:\data\sales.xlsx in Sheet1.
Create a summary sheet that shows:
1. Total sales by product
2. Sales trends
3. Top performing products

Use formulas and professional formatting.
```

### Generate Monthly Report
```
Create a professional monthly report with:
- Current date and month
- Key metrics and KPIs
- A data table with sample numbers
- Summary statistics at the bottom

Make it look corporate and polished.
```

### Backup and Archive
```
Back up the file C:\data\current.xlsx by:
1. Copying the current data sheet
2. Creating a timestamped backup sheet
3. Keeping the original untouched
```

---

## Best Practices

### File Path Management
✅ Always use absolute paths
✅ Use forward slashes or escaped backslashes
✅ Include file extensions

```python
# Good
"C:\\Users\\admin\\Documents\\file.xlsx"
"C:/Users/admin/Documents/file.xlsx"

# Bad
"file.xlsx"
"~/file.xlsx"
"\\file.xlsx"
```

### When Asking Claude

✅ Be specific about file paths
✅ Describe the desired output format
✅ Mention formatting preferences
✅ Ask for formulas when needed

```
Create a file at C:\temp\sales.xlsx with:
- Product names in column A
- Sales figures in column B
- Formatted with bold headers and currency format
- Include a SUM formula at the bottom
```

### Error Recovery

If something goes wrong:
1. Ask Claude to check the file: "What's in C:\temp\file.xlsx?"
2. Ask to fix formatting: "Fix the formatting in Sheet1"
3. Ask to recreate: "Recreate the file with proper structure"

---

## Advanced Workflows

### Workflow 1: Monthly Report Generation
```
1. Read previous month data from "data.xlsx"
2. Create new "Report_{Month}.xlsx"
3. Copy data and add analysis
4. Format professionally
5. Backup original file
```

### Workflow 2: Data Consolidation
```
1. Read data from multiple sheets
2. Create master summary sheet
3. Add formulas for calculations
4. Create tables for filtering
5. Generate summary statistics
```

### Workflow 3: Template Creation
```
1. Create blank template file
2. Add headers and structure
3. Add sample data
4. Format professionally
5. Save as template
```

---

## Security Considerations

⚠️ **Important:**
- Don't share file paths with sensitive locations
- Be careful with credentials in file paths
- Consider using relative paths in shared configs
- Validate file operations before accepting

---

## Performance Tips

1. **Use specific ranges**: Don't read entire files
2. **Batch operations**: Multiple writes in one request
3. **Create tables**: For better filtering and performance
4. **Use formulas**: Let Excel do calculations
5. **Close when done**: Free resources

---

## Additional Resources

| Resource | Link |
|----------|------|
| Full Documentation | `EXCEL_MCP_README.md` |
| Quick Start Guide | `GETTING_STARTED.md` |
| Examples | `excel_mcp_examples.py` |
| MCP Protocol | https://modelcontextprotocol.io/ |
| OpenPyXL Docs | https://openpyxl.readthedocs.io/ |

---

## Getting Help

If integration doesn't work:

1. **Check config syntax**: Use a JSON validator
2. **Verify file paths**: Make them absolute
3. **Test Python**: Run `python --version`
4. **Install dependencies**: `pip install -r requirements.txt`
5. **Check logs**: Look at Claude Desktop logs
6. **Restart everything**: Close and reopen Claude

---

**You're all set! Start using Excel with Claude Desktop! 🎉**
