"""
Excel MCP HTTP Server - Exposes Excel MCP Server via HTTP using FastAPI
Allows web_app_Testing.py and other clients to connect via streamable_http transport
"""

import asyncio
import json
import logging
from typing import Any, Dict
from fastmcp import FastMCP, HTTPException
from pydantic import BaseModel
import uvicorn
from excel_mcp_server import ExcelMCPServer

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = FastMCP(title="Excel MCP HTTP Server")

# Initialize Excel MCP Server once
excel_server = ExcelMCPServer()


# ============================================================================
# Request/Response Models
# ============================================================================

class ToolCall(BaseModel):
    tool_name: str
    arguments: Dict[str, Any]


class ToolResponse(BaseModel):
    status: str
    data: Any = None
    message: str = None


# ============================================================================
# Health Check
# ============================================================================

@app.get("/health")
async def health():
    return {"status": "ok", "service": "Excel MCP Server"}


# ============================================================================
# List Available Tools
# ============================================================================

@app.get("/tools")
async def list_tools():
    """List all available Excel tools."""
    return {
        "tools": [
            {
                "name": "excel_describe_sheets",
                "description": "List all sheet information of specified Excel file",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "fileAbsolutePath": {
                            "type": "string",
                            "description": "Absolute path to the Excel file",
                        }
                    },
                    "required": ["fileAbsolutePath"],
                },
            },
            {
                "name": "excel_read_sheet",
                "description": "Read values from Excel sheet with pagination",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "fileAbsolutePath": {
                            "type": "string",
                            "description": "Absolute path to the Excel file",
                        },
                        "sheetName": {
                            "type": "string",
                            "description": "Sheet name in the Excel file",
                        },
                        "range": {
                            "type": "string",
                            "description": 'Range of cells to read (e.g., "A1:C10")',
                        },
                        "showFormula": {
                            "type": "boolean",
                            "description": "Show formula instead of value (default: false)",
                            "default": False,
                        },
                        "showStyle": {
                            "type": "boolean",
                            "description": "Show style information for cells (default: false)",
                            "default": False,
                        },
                    },
                    "required": ["fileAbsolutePath", "sheetName"],
                },
            },
            {
                "name": "excel_write_to_sheet",
                "description": "Write values to the Excel sheet",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "fileAbsolutePath": {
                            "type": "string",
                            "description": "Absolute path to the Excel file",
                        },
                        "sheetName": {
                            "type": "string",
                            "description": "Sheet name in the Excel file",
                        },
                        "newSheet": {
                            "type": "boolean",
                            "description": "Create a new sheet if true, otherwise write to existing",
                        },
                        "range": {
                            "type": "string",
                            "description": 'Range of cells (e.g., "A1:C10")',
                        },
                        "values": {
                            "type": "array",
                            "description": "2D array of values. Formulas should start with '='",
                            "items": {"type": "array"},
                        },
                    },
                    "required": [
                        "fileAbsolutePath",
                        "sheetName",
                        "range",
                        "values",
                    ],
                },
            },
            {
                "name": "excel_create_table",
                "description": "Create a table in the Excel sheet",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "fileAbsolutePath": {
                            "type": "string",
                            "description": "Absolute path to the Excel file",
                        },
                        "sheetName": {
                            "type": "string",
                            "description": "Sheet name where the table is created",
                        },
                        "range": {
                            "type": "string",
                            "description": 'Range to be a table (e.g., "A1:C10")',
                        },
                        "tableName": {
                            "type": "string",
                            "description": "Table name to be created",
                        },
                    },
                    "required": [
                        "fileAbsolutePath",
                        "sheetName",
                        "range",
                        "tableName",
                    ],
                },
            },
            {
                "name": "excel_copy_sheet",
                "description": "Copy existing sheet to a new sheet",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "fileAbsolutePath": {
                            "type": "string",
                            "description": "Absolute path to the Excel file",
                        },
                        "srcSheetName": {
                            "type": "string",
                            "description": "Source sheet name in the Excel file",
                        },
                        "dstSheetName": {
                            "type": "string",
                            "description": "Sheet name to be copied to",
                        },
                    },
                    "required": [
                        "fileAbsolutePath",
                        "srcSheetName",
                        "dstSheetName",
                    ],
                },
            },
            {
                "name": "excel_format_range",
                "description": "Format cells in the Excel sheet with style information",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "fileAbsolutePath": {
                            "type": "string",
                            "description": "Absolute path to the Excel file",
                        },
                        "sheetName": {
                            "type": "string",
                            "description": "Sheet name in the Excel file",
                        },
                        "range": {
                            "type": "string",
                            "description": 'Range of cells (e.g., "A1:C3")',
                        },
                        "styles": {
                            "type": "array",
                            "description": "2D array of style objects for each cell",
                            "items": {"type": "array"},
                        },
                    },
                    "required": [
                        "fileAbsolutePath",
                        "sheetName",
                        "range",
                        "styles",
                    ],
                },
            },
        ]
    }


# ============================================================================
# Call Tool Endpoint
# ============================================================================

@app.post("/call_tool")
async def call_tool(request: ToolCall) -> ToolResponse:
    """Call an Excel tool and return the result."""
    try:
        tool_name = request.tool_name
        arguments = request.arguments

        logger.info(f"Calling tool: {tool_name} with args: {arguments}")

        # Dispatch to the appropriate tool
        if tool_name == "excel_describe_sheets":
            result = excel_server.describe_sheets(arguments["fileAbsolutePath"])
        elif tool_name == "excel_read_sheet":
            result = excel_server.read_sheet(
                arguments["fileAbsolutePath"],
                arguments["sheetName"],
                arguments.get("range"),
                arguments.get("showFormula", False),
                arguments.get("showStyle", False),
            )
        elif tool_name == "excel_write_to_sheet":
            result = excel_server.write_to_sheet(
                arguments["fileAbsolutePath"],
                arguments["sheetName"],
                arguments["range"],
                arguments["values"],
                arguments.get("newSheet", False),
            )
        elif tool_name == "excel_create_table":
            result = excel_server.create_table(
                arguments["fileAbsolutePath"],
                arguments["sheetName"],
                arguments["range"],
                arguments["tableName"],
            )
        elif tool_name == "excel_copy_sheet":
            result = excel_server.copy_sheet(
                arguments["fileAbsolutePath"],
                arguments["srcSheetName"],
                arguments["dstSheetName"],
            )
        elif tool_name == "excel_format_range":
            result = excel_server.format_range(
                arguments["fileAbsolutePath"],
                arguments["sheetName"],
                arguments["range"],
                arguments["styles"],
            )
        else:
            raise ValueError(f"Unknown tool: {tool_name}")

        logger.info(f"Tool {tool_name} returned: {result}")
        return ToolResponse(**result)

    except Exception as e:
        logger.error(f"Error calling tool {request.tool_name}: {str(e)}")
        raise HTTPException(status_code=400, detail=str(e))


# ============================================================================
# Tool Call Endpoint (Alternate POST format)
# ============================================================================

@app.post("/tools/{tool_name}")
async def call_tool_by_name(tool_name: str, args: Dict[str, Any]):
    """Alternative endpoint: POST /tools/{tool_name} with body = arguments."""
    request = ToolCall(tool_name=tool_name, arguments=args)
    return await call_tool(request)


# ============================================================================
# Main
# ============================================================================

def main():
    """Start the HTTP server."""
    import os
    port = int(os.getenv("EXCEL_MCP_HTTP_PORT", 8001))
    host = os.getenv("EXCEL_MCP_HTTP_HOST", "127.0.0.1")

    logger.info(f"Starting Excel MCP HTTP Server on {host}:{port}")
    uvicorn.run(app, host=host, port=port, log_level="info")


if __name__ == "__main__":
    main()
