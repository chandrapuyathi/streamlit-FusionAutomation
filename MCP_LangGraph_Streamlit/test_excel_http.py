#!/usr/bin/env python3
"""
Test script for Excel MCP HTTP Server
Run this to verify the HTTP server is working correctly
"""

import requests
import json
import sys
import time

BASE_URL = "http://127.0.0.1:8001"
TIMEOUT = 5


def test_health():
    """Test /health endpoint"""
    print("\n1️⃣ Testing health endpoint...")
    try:
        resp = requests.get(f"{BASE_URL}/health", timeout=TIMEOUT)
        if resp.status_code == 200:
            print(f"   ✅ Health: {resp.json()}")
            return True
        else:
            print(f"   ❌ Health check failed: {resp.status_code}")
            return False
    except Exception as e:
        print(f"   ❌ Cannot connect to server: {e}")
        print(f"   → Make sure to run: python excel_mcp_http_server.py")
        return False


def test_tools_list():
    """Test /tools endpoint"""
    print("\n2️⃣ Testing tools list endpoint...")
    try:
        resp = requests.get(f"{BASE_URL}/tools", timeout=TIMEOUT)
        if resp.status_code == 200:
            data = resp.json()
            tools = data.get("tools", [])
            print(f"   ✅ Found {len(tools)} tools:")
            for tool in tools:
                print(f"      - {tool['name']}")
            return True
        else:
            print(f"   ❌ Tools list failed: {resp.status_code}")
            return False
    except Exception as e:
        print(f"   ❌ Error: {e}")
        return False


def test_describe_sheets(file_path):
    """Test excel_describe_sheets tool"""
    print(f"\n3️⃣ Testing excel_describe_sheets with file: {file_path}...")
    try:
        resp = requests.post(
            f"{BASE_URL}/call_tool",
            json={
                "tool_name": "excel_describe_sheets",
                "arguments": {"fileAbsolutePath": file_path}
            },
            timeout=TIMEOUT
        )
        if resp.status_code == 200:
            result = resp.json()
            if result.get("status") == "success":
                sheets = result.get("data", {}).get("sheets", [])
                print(f"   ✅ Found {len(sheets)} sheets:")
                for sheet in sheets:
                    print(f"      - {sheet['name']} ({sheet.get('max_row', '?')} rows)")
                return True
            else:
                print(f"   ⚠️  Tool ran but returned error: {result.get('message')}")
                return False
        else:
            print(f"   ❌ Failed: {resp.status_code} - {resp.text}")
            return False
    except Exception as e:
        print(f"   ⚠️  Error (might be file not found): {e}")
        return False


def test_read_sheet(file_path, sheet_name):
    """Test excel_read_sheet tool"""
    print(f"\n4️⃣ Testing excel_read_sheet ({sheet_name})...")
    try:
        resp = requests.post(
            f"{BASE_URL}/call_tool",
            json={
                "tool_name": "excel_read_sheet",
                "arguments": {
                    "fileAbsolutePath": file_path,
                    "sheetName": sheet_name
                }
            },
            timeout=TIMEOUT
        )
        if resp.status_code == 200:
            result = resp.json()
            if result.get("status") == "success":
                data = result.get("data", [])
                print(f"   ✅ Read {len(data)} rows from {sheet_name}")
                if data:
                    print(f"      First row: {data[0]}")
                return True
            else:
                print(f"   ⚠️  Tool ran but returned error: {result.get('message')}")
                return False
        else:
            print(f"   ❌ Failed: {resp.status_code}")
            return False
    except Exception as e:
        print(f"   ⚠️  Error: {e}")
        return False


def main():
    """Run all tests"""
    print("=" * 60)
    print("Excel MCP HTTP Server - Integration Test")
    print("=" * 60)
    
    # Test 1: Health
    if not test_health():
        print("\n❌ Server not running. Start it with:")
        print("   python excel_mcp_http_server.py")
        sys.exit(1)
    
    # Test 2: Tools list
    if not test_tools_list():
        print("\n❌ Could not retrieve tools list")
        sys.exit(1)
    
    # Test 3 & 4: Actual operations (optional, requires a test file)
    test_file = r"C:\Users\admin\Documents\Visual Studio Projects\MCP_LangGraph_Streamlit\test_sample.xlsx"
    print(f"\n   (Optional tests with {test_file})")
    test_describe_sheets(test_file)
    test_read_sheet(test_file, "Sheet1")
    
    # Summary
    print("\n" + "=" * 60)
    print("✅ Excel MCP HTTP Server is ready!")
    print("=" * 60)
    print("\nUsage in web_app_Testing.py:")
    print("  - Server URL: http://127.0.0.1:8001")
    print("  - Transport: streamable_http")
    print("  - Tools: excel_describe_sheets, excel_read_sheet, etc.")
    print("\nStart the server with:")
    print("  python excel_mcp_http_server.py")
    print("\nThen run web app with:")
    print("  streamlit run web_app_Testing.py")
    print("=" * 60)


if __name__ == "__main__":
    main()
