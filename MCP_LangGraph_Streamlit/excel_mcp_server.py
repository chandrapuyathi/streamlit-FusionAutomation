"""
Excel MCP Server - A Model Context Protocol server for Excel operations
Similar to negokaz/excel-mcp-server but implemented in Python
"""

import json
import logging
import os
from typing import Any, Optional
from dataclasses import dataclass
from enum import Enum

from mcp.server import Server
from mcp.types import TextContent, Tool
import mcp.types as types

from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.table import Table, TableStyleInfo
import pandas as pd

# Setup logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


class ExcelMCPServer:
    """Main Excel MCP Server class handling all Excel operations."""

    def __init__(self):
        self.server = Server("excel-mcp-server")
        self._setup_handlers()

    def _setup_handlers(self):
        """Register all tool handlers with the MCP server."""
        
        @self.server.list_tools()
        async def list_tools() -> list[Tool]:
            """List all available Excel tools."""
            return [
                Tool(
                    name="excel_describe_sheets",
                    description="List all sheet information of specified Excel file",
                    inputSchema={
                        "type": "object",
                        "properties": {
                            "fileAbsolutePath": {
                                "type": "string",
                                "description": "Absolute path to the Excel file",
                            }
                        },
                        "required": ["fileAbsolutePath"],
                    },
                ),
                Tool(
                    name="excel_read_sheet",
                    description="Read values from Excel sheet with pagination",
                    inputSchema={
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
                ),
                Tool(
                    name="excel_write_to_sheet",
                    description="Write values to the Excel sheet",
                    inputSchema={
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
                ),
                Tool(
                    name="excel_create_table",
                    description="Create a table in the Excel sheet",
                    inputSchema={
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
                ),
                Tool(
                    name="excel_copy_sheet",
                    description="Copy existing sheet to a new sheet",
                    inputSchema={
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
                ),
                Tool(
                    name="excel_format_range",
                    description="Format cells in the Excel sheet with style information",
                    inputSchema={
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
                ),
            ]

        @self.server.call_tool()
        async def call_tool(name: str, arguments: dict) -> list[TextContent]:
            """Handle tool calls."""
            try:
                if name == "excel_describe_sheets":
                    result = self.describe_sheets(arguments["fileAbsolutePath"])
                elif name == "excel_read_sheet":
                    result = self.read_sheet(
                        arguments["fileAbsolutePath"],
                        arguments["sheetName"],
                        arguments.get("range"),
                        arguments.get("showFormula", False),
                        arguments.get("showStyle", False),
                    )
                elif name == "excel_write_to_sheet":
                    result = self.write_to_sheet(
                        arguments["fileAbsolutePath"],
                        arguments["sheetName"],
                        arguments["range"],
                        arguments["values"],
                        arguments.get("newSheet", False),
                    )
                elif name == "excel_create_table":
                    result = self.create_table(
                        arguments["fileAbsolutePath"],
                        arguments["sheetName"],
                        arguments["range"],
                        arguments["tableName"],
                    )
                elif name == "excel_copy_sheet":
                    result = self.copy_sheet(
                        arguments["fileAbsolutePath"],
                        arguments["srcSheetName"],
                        arguments["dstSheetName"],
                    )
                elif name == "excel_format_range":
                    result = self.format_range(
                        arguments["fileAbsolutePath"],
                        arguments["sheetName"],
                        arguments["range"],
                        arguments["styles"],
                    )
                else:
                    result = f"Unknown tool: {name}"

                return [TextContent(type="text", text=json.dumps(result, indent=2))]

            except Exception as e:
                logger.error(f"Error calling tool {name}: {e}")
                return [TextContent(type="text", text=f"Error: {str(e)}")]

    def describe_sheets(self, file_path: str) -> dict:
        """List all sheet information from the Excel file."""
        try:
            wb = load_workbook(file_path, data_only=True)
            sheets = []
            
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                sheets.append({
                    "name": sheet,
                    "dimensions": ws.dimensions,
                    "max_row": ws.max_row,
                    "max_column": ws.max_column,
                })
            
            wb.close()
            return {"status": "success", "sheets": sheets}
        except Exception as e:
            return {"status": "error", "message": str(e)}

    def read_sheet(
        self,
        file_path: str,
        sheet_name: str,
        cell_range: Optional[str] = None,
        show_formula: bool = False,
        show_style: bool = False,
    ) -> dict:
        """Read values from Excel sheet."""
        try:
            wb = load_workbook(file_path)
            ws = wb[sheet_name]
            
            # Default to all data if no range specified
            if cell_range is None:
                cell_range = ws.dimensions
            
            # Parse range
            min_col, min_row, max_col, max_row = range_boundaries(cell_range)
            
            data = []
            for row in ws.iter_rows(
                min_row=min_row,
                max_row=max_row,
                min_col=min_col,
                max_col=max_col,
                values_only=not show_formula,
            ):
                row_data = []
                for cell in row:
                    # When values_only=True (show_formula is False), 'cell' is the raw value
                    # When values_only=False (show_formula is True), 'cell' is an openpyxl Cell
                    if show_formula:
                        # cell is a Cell object; return its value (formula or value)
                        row_data.append(cell.value if cell is not None else None)
                    else:
                        # cell is a raw value (possibly None)
                        row_data.append(cell)
                data.append(row_data)
            
            wb.close()
            return {
                "status": "success",
                "data": data,
                "range": cell_range,
                "sheet": sheet_name,
            }
        except Exception as e:
            return {"status": "error", "message": str(e)}

    def write_to_sheet(
        self,
        file_path: str,
        sheet_name: str,
        cell_range: str,
        values: list[list],
        new_sheet: bool = False,
    ) -> dict:
        """Write values to Excel sheet."""
        try:
            if os.path.exists(file_path):
                wb = load_workbook(file_path)
            else:
                wb = Workbook()
            
            # Create or get sheet
            if new_sheet or sheet_name not in wb.sheetnames:
                if sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                else:
                    ws = wb.create_sheet(sheet_name)
            else:
                ws = wb[sheet_name]
            
            # Parse range
            min_col, min_row, max_col, max_row = range_boundaries(cell_range)
            
            # Write values
            for row_idx, row in enumerate(values, start=min_row):
                for col_idx, value in enumerate(row, start=min_col):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    cell.value = value
            
            wb.save(file_path)
            wb.close()
            
            return {
                "status": "success",
                "message": f"Data written to {sheet_name}!{cell_range}",
            }
        except Exception as e:
            return {"status": "error", "message": str(e)}

    def create_table(
        self,
        file_path: str,
        sheet_name: str,
        cell_range: str,
        table_name: str,
    ) -> dict:
        """Create a table in the Excel sheet."""
        try:
            wb = load_workbook(file_path)
            ws = wb[sheet_name]
            
            # Create table
            tab = Table(displayName=table_name, ref=cell_range)
            style = TableStyleInfo(
                name="TableStyleMedium2",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
            tab.tableStyleInfo = style
            ws.add_table(tab)
            
            wb.save(file_path)
            wb.close()
            
            return {
                "status": "success",
                "message": f"Table '{table_name}' created in {sheet_name}",
            }
        except Exception as e:
            return {"status": "error", "message": str(e)}

    def copy_sheet(
        self,
        file_path: str,
        src_sheet_name: str,
        dst_sheet_name: str,
    ) -> dict:
        """Copy an existing sheet to a new sheet."""
        try:
            wb = load_workbook(file_path)
            
            if src_sheet_name not in wb.sheetnames:
                return {
                    "status": "error",
                    "message": f"Sheet '{src_sheet_name}' not found",
                }
            
            src_ws = wb[src_sheet_name]
            dst_ws = wb.copy_worksheet(src_ws)
            dst_ws.title = dst_sheet_name
            
            wb.save(file_path)
            wb.close()
            
            return {
                "status": "success",
                "message": f"Sheet copied from '{src_sheet_name}' to '{dst_sheet_name}'",
            }
        except Exception as e:
            return {"status": "error", "message": str(e)}

    def format_range(
        self,
        file_path: str,
        sheet_name: str,
        cell_range: str,
        styles: list[list],
    ) -> dict:
        """Format cells in the Excel sheet."""
        try:
            from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
            
            wb = load_workbook(file_path)
            ws = wb[sheet_name]
            
            # Parse range
            min_col, min_row, max_col, max_row = range_boundaries(cell_range)
            
            # Apply styles
            for row_idx, row_styles in enumerate(styles, start=min_row):
                for col_idx, style_obj in enumerate(row_styles, start=min_col):
                    if style_obj is None:
                        continue
                    
                    cell = ws.cell(row=row_idx, column=col_idx)
                    
                    # Apply font styling
                    if "font" in style_obj:
                        font_props = style_obj["font"]
                        cell.font = Font(
                            bold=font_props.get("bold", False),
                            italic=font_props.get("italic", False),
                            size=font_props.get("size", 11),
                            color=font_props.get("color"),
                        )
                    
                    # Apply fill/background
                    if "fill" in style_obj:
                        fill_props = style_obj["fill"]
                        cell.fill = PatternFill(
                            fill_type=fill_props.get("type", "solid"),
                            fgColor=fill_props.get("color"),
                        )
                    
                    # Apply number format
                    if "numFmt" in style_obj:
                        cell.number_format = style_obj["numFmt"]
            
            wb.save(file_path)
            wb.close()
            
            return {
                "status": "success",
                "message": f"Formatting applied to {sheet_name}!{cell_range}",
            }
        except Exception as e:
            return {"status": "error", "message": str(e)}

    async def run(self):
        """Run the MCP server."""
        async with self.server:
            logger.info("Excel MCP Server running...")


def main():
    """Main entry point."""
    import asyncio
    
    server = ExcelMCPServer()
    asyncio.run(server.run())


if __name__ == "__main__":
    main()
