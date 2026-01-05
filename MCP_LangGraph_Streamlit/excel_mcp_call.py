"""
CLI shim to call methods from `excel_mcp_server.ExcelMCPServer`.
Usage: python excel_mcp_call.py <tool_name> '<json_args>'

This bypasses MCP protocol for quick local testing. It imports the server
implementation and calls the corresponding method directly.
"""
import sys
import json
import os

# Ensure the workspace root is on sys.path
ROOT = os.path.dirname(__file__)
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

try:
    from excel_mcp_server import ExcelMCPServer
except Exception as e:
    print(json.dumps({"status": "error", "message": f"Failed to import excel_mcp_server: {e}"}))
    sys.exit(1)


def main(argv):
    if len(argv) < 3:
        print(json.dumps({"status": "error", "message": "Usage: excel_mcp_call.py <tool_name> '<json_args>'"}))
        return 2

    tool = argv[1]
    try:
        args = json.loads(argv[2])
    except Exception as e:
        print(json.dumps({"status": "error", "message": f"Invalid JSON args: {e}"}))
        return 3

    server = ExcelMCPServer()

    try:
        if tool == "excel_describe_sheets":
            res = server.describe_sheets(args.get("fileAbsolutePath"))
        elif tool == "excel_read_sheet":
            res = server.read_sheet(
                args.get("fileAbsolutePath"),
                args.get("sheetName"),
                args.get("range"),
                args.get("showFormula", False),
                args.get("showStyle", False),
            )
        elif tool == "excel_write_to_sheet":
            res = server.write_to_sheet(
                args.get("fileAbsolutePath"),
                args.get("sheetName"),
                args.get("range"),
                args.get("values"),
                args.get("newSheet", False),
            )
        elif tool == "excel_create_table":
            res = server.create_table(
                args.get("fileAbsolutePath"),
                args.get("sheetName"),
                args.get("range"),
                args.get("tableName"),
            )
        elif tool == "excel_copy_sheet":
            res = server.copy_sheet(
                args.get("fileAbsolutePath"),
                args.get("srcSheetName"),
                args.get("dstSheetName"),
            )
        elif tool == "excel_format_range":
            res = server.format_range(
                args.get("fileAbsolutePath"),
                args.get("sheetName"),
                args.get("range"),
                args.get("styles"),
            )
        else:
            res = {"status": "error", "message": f"Unknown tool: {tool}"}

        print(json.dumps(res))
        return 0

    except Exception as e:
        print(json.dumps({"status": "error", "message": str(e)}))
        return 4


if __name__ == "__main__":
    sys.exit(main(sys.argv))
