"""
LangGraph Excel Adapter (subprocess wrapper)
Calls `excel_mcp_call.py` CLI to invoke Excel MCP Server methods.
"""
from typing import Any, Dict, Optional
import json
import subprocess
import shutil
import sys
import os


class ExcelMCPAdapter:
    """Adapter that forwards calls to the Excel MCP Server via a CLI shim.

    The shim `excel_mcp_call.py` calls into the local `excel_mcp_server` implementation
    so this adapter can use subprocess to make tool calls without requiring an MCP
    client library.
    """

    def __init__(self, mcp_command: Optional[list] = None):
        # Default: call the local wrapper with the current python interpreter
        if mcp_command is None:
            python = sys.executable or "python"
            self.mcp_command = [python, os.path.join(os.getcwd(), "excel_mcp_call.py")]
        else:
            self.mcp_command = mcp_command

        # Validate executable
        if not shutil.which(self.mcp_command[0]):
            raise RuntimeError(f"Python executable not found: {self.mcp_command[0]}")

    def call_tool(self, tool_name: str, arguments: Dict[str, Any]) -> Dict[str, Any]:
        args_json = json.dumps(arguments)
        cmd = self.mcp_command + [tool_name, args_json]
        proc = subprocess.run(cmd, capture_output=True, text=True)

        if proc.returncode != 0:
            raise RuntimeError(f"Tool call failed: {proc.stderr.strip()}")

        try:
            return json.loads(proc.stdout)
        except Exception as e:
            raise RuntimeError(f"Failed to parse tool output: {e}\nOutput: {proc.stdout}")


class ExcelTools:
    def __init__(self, adapter: ExcelMCPAdapter):
        self.adapter = adapter

    def describe_sheets(self, file_path: str) -> Dict[str, Any]:
        return self.adapter.call_tool("excel_describe_sheets", {"fileAbsolutePath": file_path})

    def read_sheet(self, file_path: str, sheet_name: str, cell_range: str = None, show_formula: bool = False) -> Dict[str, Any]:
        args = {"fileAbsolutePath": file_path, "sheetName": sheet_name}
        if cell_range:
            args["range"] = cell_range
        args["showFormula"] = show_formula
        return self.adapter.call_tool("excel_read_sheet", args)

    def write_to_sheet(self, file_path: str, sheet_name: str, cell_range: str, values, new_sheet: bool = False) -> Dict[str, Any]:
        return self.adapter.call_tool("excel_write_to_sheet", {
            "fileAbsolutePath": file_path,
            "sheetName": sheet_name,
            "range": cell_range,
            "values": values,
            "newSheet": new_sheet,
        })


if __name__ == "__main__":
    # Simple smoke test when run directly
    adapter = ExcelMCPAdapter()
    tools = ExcelTools(adapter)
    print("Adapter ready. Example usage:")
    print("tools.describe_sheets('excel_files/test_adapter.xlsx')")
