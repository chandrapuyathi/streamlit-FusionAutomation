# Excel MCP Server HTTP Integration Guide

## Setup: Excel MCP Server with Streamable HTTP Transport

You now have the Excel MCP Server integrated into `web_app_Testing.py` using **streamable_http** transport. This means:

- The Excel MCP server runs as an **HTTP service** on port **8001**
- `web_app_Testing.py` connects to it via HTTP requests
- All Excel tools are available to your LangGraph + OpenAI agents

## Quick Start (3 steps)

### Step 1: Install Dependencies
```bash
pip install -r requirements.txt
```

### Step 2: Start the Excel MCP HTTP Server (Terminal 1)
```bash
python excel_mcp_http_server.py
```

Expected output:
```
INFO:     Started server process [XXXX]
INFO:     Uvicorn running on http://127.0.0.1:8001
```

### Step 3: Run Your Web App (Terminal 2)
```bash
streamlit run web_app_Testing.py
```

Your Streamlit app will now:
- Connect to **Fusion Automation MCP** via stdio (as before)
- Connect to **Excel MCP** via HTTP on port 8001 (new)
- Both sets of tools available to the LangGraph agent

---

## Architecture

```
┌─────────────────────────────────────────┐
│   web_app_Testing.py (Streamlit)        │
│   - MultiServerMCPClient                │
│     ├─ Fusion_Automation (stdio)         │
│     └─ Excel MCP (streamable_http)       │
└────────┬────────────────────────────────┘
         │
         │ HTTP POST /call_tool
         │
┌────────▼────────────────────────────────┐
│  excel_mcp_http_server.py (FastAPI)     │
│  - Port: 8001                           │
│  - Exposes Excel tools via HTTP         │
└────────┬────────────────────────────────┘
         │
         │ Direct calls
         │
┌────────▼────────────────────────────────┐
│  excel_mcp_server.py                    │
│  - Core Excel operations                │
│  - Read/Write/Format/Table/etc          │
└─────────────────────────────────────────┘
```

---

## Available Excel Tools (via HTTP)

All 6 Excel tools are now available through the HTTP API:

1. **excel_describe_sheets** - List all sheets
2. **excel_read_sheet** - Read data from sheet
3. **excel_write_to_sheet** - Write data to sheet
4. **excel_create_table** - Create formatted table
5. **excel_copy_sheet** - Copy sheet
6. **excel_format_range** - Format cells

---

## Direct HTTP Calls (for testing)

### Example 1: Check Server Health
```bash
curl http://127.0.0.1:8001/health
```

Response:
```json
{"status": "ok", "service": "Excel MCP Server"}
```

### Example 2: List Available Tools
```bash
curl http://127.0.0.1:8001/tools
```

Response: Returns all 6 tools with their schemas.

### Example 3: Call a Tool (Describe Sheets)
```bash
curl -X POST http://127.0.0.1:8001/call_tool \
  -H "Content-Type: application/json" \
  -d '{
    "tool_name": "excel_describe_sheets",
    "arguments": {
      "fileAbsolutePath": "C:\\path\\to\\your\\file.xlsx"
    }
  }'
```

### Example 4: Read Data
```bash
curl -X POST http://127.0.0.1:8001/call_tool \
  -H "Content-Type: application/json" \
  -d '{
    "tool_name": "excel_read_sheet",
    "arguments": {
      "fileAbsolutePath": "C:\\path\\to\\your\\file.xlsx",
      "sheetName": "Sheet1",
      "range": "A1:D10"
    }
  }'
```

---

## Configuration

### Environment Variables (optional)

Create or add to your `.env` file:

```env
# Excel MCP HTTP Server settings
EXCEL_MCP_HTTP_HOST=127.0.0.1
EXCEL_MCP_HTTP_PORT=8001
```

### Changing the Port

Edit `excel_mcp_http_server.py`:
```python
port = int(os.getenv("EXCEL_MCP_HTTP_PORT", 8001))  # Change default here
```

Or set environment variable:
```bash
set EXCEL_MCP_HTTP_PORT=8002
python excel_mcp_http_server.py
```

---

## How `web_app_Testing.py` Uses It

The integration in `web_app_Testing.py`:

```python
# The MCP client now includes both servers
client = MultiServerMCPClient({
    "fusion_Automation": {
        "transport": "stdio",
        "command": "...",
        "args": [...]
    },
    "excel": {
        "transport": "streamable_http",
        "url": "http://127.0.0.1:8001"  # <-- Excel MCP HTTP
    }
})

# Both tool sets available to the LangGraph agent
tools = await client.get_tools()  # Includes both Fusion + Excel tools
```

When the user runs automation:
1. LangGraph agent calls tools from both Fusion Automation and Excel MCP
2. Excel tools can be used to read/write/format the output Excel file
3. All done seamlessly within the same workflow

---

## Troubleshooting

### Error: "Connection refused"
- Make sure `excel_mcp_http_server.py` is running
- Check it's on port 8001: `python excel_mcp_http_server.py`

### Error: "404 Not Found" on /call_tool
- Verify the endpoint is correct: `http://127.0.0.1:8001/call_tool`
- Check server logs for details

### Error: "File not found"
- Use absolute paths: `C:\\Users\\admin\\path\\to\\file.xlsx`
- Not relative paths: `file.xlsx`

### Excel file not updating
- Verify the file path in your `.env` EXCEL_PATH variable
- Check file permissions and Excel is not open

### Server won't start on port 8001
- Port may be in use: check with `netstat -ano | findstr 8001`
- Change to different port in environment variables

---

## Testing the Integration

Create `test_excel_http.py`:

```python
import requests
import json

BASE_URL = "http://127.0.0.1:8001"

def test_health():
    resp = requests.get(f"{BASE_URL}/health")
    print("Health:", resp.json())

def test_describe_sheets(file_path):
    resp = requests.post(
        f"{BASE_URL}/call_tool",
        json={
            "tool_name": "excel_describe_sheets",
            "arguments": {"fileAbsolutePath": file_path}
        }
    )
    print("Sheets:", resp.json())

def test_read_sheet(file_path, sheet_name):
    resp = requests.post(
        f"{BASE_URL}/call_tool",
        json={
            "tool_name": "excel_read_sheet",
            "arguments": {
                "fileAbsolutePath": file_path,
                "sheetName": sheet_name
            }
        }
    )
    print("Data:", resp.json())

if __name__ == "__main__":
    test_health()
    test_describe_sheets(r"C:\path\to\test.xlsx")
    test_read_sheet(r"C:\path\to\test.xlsx", "Sheet1")
```

Run with:
```bash
python test_excel_http.py
```

---

## What's New in `web_app_Testing.py`

1. **MCP Client Config** - Added Excel MCP server via streamable_http
2. **HTTP Request** - Reads Summary sheet via HTTP after automation runs
3. **Preview Display** - Shows Summary data in Streamlit UI
4. **Error Handling** - Graceful fallback if Excel server is unavailable

---

## Next Steps

1. **Verify both servers are running** (Fusion + Excel MCP HTTP)
2. **Test the web app** - Run automation and check Summary sheet preview
3. **Extend tools** - Add more Excel operations as needed
4. **Production** - Deploy Excel MCP server alongside web app

---

## Summary

You now have:

✅ **Excel MCP HTTP Server** running on port 8001  
✅ **web_app_Testing.py** connected via streamable_http transport  
✅ **All 6 Excel tools** available to LangGraph agents  
✅ **Automatic Summary sheet reading** after automation  
✅ **Easy HTTP API** for direct tool calls  

**Ready to use!** Start both servers and enjoy automated Excel operations. 🎉
