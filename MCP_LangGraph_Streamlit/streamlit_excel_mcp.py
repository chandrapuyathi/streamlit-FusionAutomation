"""
Excel MCP Server - Streamlit Web Application
Interactive UI for Excel file operations
"""

import streamlit as st
import pandas as pd
import json
from pathlib import Path
from excel_mcp_server import ExcelMCPServer


st.set_page_config(
    page_title="Excel MCP Server",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Initialize session state
if "server" not in st.session_state:
    st.session_state.server = ExcelMCPServer()

if "current_file" not in st.session_state:
    st.session_state.current_file = None

if "current_sheet" not in st.session_state:
    st.session_state.current_sheet = None


def main():
    st.title("📊 Excel MCP Server")
    st.write("A powerful tool for reading, writing, and managing Excel files")

    server = st.session_state.server

    # Sidebar for file selection
    with st.sidebar:
        st.header("File Management")
        
        file_path = st.text_input(
            "Excel File Path:",
            placeholder="C:\\path\\to\\file.xlsx",
            help="Enter the absolute path to your Excel file"
        )
        
        if file_path and st.button("📂 Load File", use_container_width=True):
            st.session_state.current_file = file_path
            st.success(f"File selected: {file_path}")
            st.rerun()

    # Main content area
    if not st.session_state.current_file:
        st.info("👈 Enter a file path in the sidebar to get started")
        
        # Show example usage
        with st.expander("📖 Example Usage", expanded=True):
            st.code("""
# Example: Read from Excel
result = server.read_sheet(
    "C:\\path\\to\\file.xlsx",
    "Sheet1",
    "A1:D10"
)

# Example: Write to Excel
data = [
    ["Name", "Age"],
    ["John", 30],
    ["Jane", 25]
]
server.write_to_sheet(
    "C:\\path\\to\\file.xlsx",
    "Sheet1",
    "A1:B3",
    data
)

# Example: Create table
server.create_table(
    "C:\\path\\to\\file.xlsx",
    "Sheet1",
    "A1:B3",
    "MyTable"
)
            """, language="python")
        return

    # File operations
    st.header("📑 File Operations")
    
    # Describe sheets
    if st.button("🔍 Analyze File", use_container_width=True, key="analyze"):
        try:
            result = server.describe_sheets(st.session_state.current_file)
            
            if result["status"] == "success":
                st.success("File analyzed successfully")
                
                # Display sheets information
                sheets_data = result["sheets"]
                
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Total Sheets", len(sheets_data))
                
                # Create dataframe for sheets
                sheets_df = pd.DataFrame([
                    {
                        "Sheet Name": sheet["name"],
                        "Max Row": sheet.get("max_row", "N/A"),
                        "Max Column": sheet.get("max_column", "N/A"),
                        "Dimensions": sheet.get("dimensions", "N/A")
                    }
                    for sheet in sheets_data
                ])
                
                st.dataframe(sheets_df, use_container_width=True)
                
                # Store sheets for later use
                st.session_state.sheets = [s["name"] for s in sheets_data]
            else:
                st.error(f"Error: {result.get('message', 'Unknown error')}")
        except Exception as e:
            st.error(f"Failed to analyze file: {str(e)}")

    st.divider()
    
    # Read Sheet
    st.header("📖 Read Sheet")
    
    col1, col2 = st.columns(2)
    
    with col1:
        sheet_name = st.text_input(
            "Sheet Name:",
            value=st.session_state.current_sheet or "Sheet1"
        )
    
    with col2:
        cell_range = st.text_input(
            "Cell Range (optional):",
            placeholder="A1:D10",
            help="Leave empty to read all data"
        )
    
    col1, col2 = st.columns(2)
    with col1:
        show_formula = st.checkbox("Show Formulas", value=False)
    with col2:
        show_style = st.checkbox("Show Style Info", value=False)
    
    if st.button("📖 Read Data", use_container_width=True, key="read"):
        try:
            result = server.read_sheet(
                st.session_state.current_file,
                sheet_name,
                cell_range if cell_range else None,
                show_formula,
                show_style
            )
            
            if result["status"] == "success":
                st.success(f"Data read from {sheet_name}")
                
                # Display data
                data = result.get("data", [])
                if data:
                    df = pd.DataFrame(data)
                    st.dataframe(df, use_container_width=True)
                    
                    # Download option
                    csv = df.to_csv(index=False)
                    st.download_button(
                        label="⬇️ Download as CSV",
                        data=csv,
                        file_name=f"{sheet_name}_data.csv",
                        mime="text/csv"
                    )
                else:
                    st.info("No data found in the specified range")
            else:
                st.error(f"Error: {result.get('message', 'Unknown error')}")
        except Exception as e:
            st.error(f"Failed to read sheet: {str(e)}")

    st.divider()
    
    # Write Sheet
    st.header("✍️ Write to Sheet")
    
    col1, col2, col3 = st.columns(3)
    
    with col1:
        write_sheet = st.text_input(
            "Sheet Name (Write):",
            value="Sheet1"
        )
    
    with col2:
        write_range = st.text_input(
            "Range:",
            placeholder="A1:C10"
        )
    
    with col3:
        new_sheet = st.checkbox("Create New Sheet")
    
    st.write("Enter data as JSON 2D array:")
    data_input = st.text_area(
        "Data (JSON format):",
        value='[["Header1", "Header2"], [1, 2], [3, 4]]',
        height=150,
        key="data_input"
    )
    
    if st.button("✍️ Write Data", use_container_width=True, key="write"):
        try:
            values = json.loads(data_input)
            result = server.write_to_sheet(
                st.session_state.current_file,
                write_sheet,
                write_range,
                values,
                new_sheet
            )
            
            if result["status"] == "success":
                st.success(result["message"])
            else:
                st.error(f"Error: {result.get('message', 'Unknown error')}")
        except json.JSONDecodeError:
            st.error("Invalid JSON format. Please check your input.")
        except Exception as e:
            st.error(f"Failed to write data: {str(e)}")

    st.divider()
    
    # Create Table
    st.header("📋 Create Table")
    
    col1, col2, col3 = st.columns(3)
    
    with col1:
        table_sheet = st.text_input(
            "Sheet Name (Table):",
            value="Sheet1",
            key="table_sheet"
        )
    
    with col2:
        table_range = st.text_input(
            "Range (Table):",
            placeholder="A1:C10"
        )
    
    with col3:
        table_name = st.text_input(
            "Table Name:",
            placeholder="MyTable"
        )
    
    if st.button("📋 Create Table", use_container_width=True, key="create_table"):
        try:
            result = server.create_table(
                st.session_state.current_file,
                table_sheet,
                table_range,
                table_name
            )
            
            if result["status"] == "success":
                st.success(result["message"])
            else:
                st.error(f"Error: {result.get('message', 'Unknown error')}")
        except Exception as e:
            st.error(f"Failed to create table: {str(e)}")

    st.divider()
    
    # Copy Sheet
    st.header("📋 Copy Sheet")
    
    col1, col2 = st.columns(2)
    
    with col1:
        src_sheet = st.text_input(
            "Source Sheet Name:",
            value="Sheet1",
            key="src_sheet"
        )
    
    with col2:
        dst_sheet = st.text_input(
            "Destination Sheet Name:",
            placeholder="Sheet1_Copy"
        )
    
    if st.button("📋 Copy Sheet", use_container_width=True, key="copy_sheet"):
        try:
            result = server.copy_sheet(
                st.session_state.current_file,
                src_sheet,
                dst_sheet
            )
            
            if result["status"] == "success":
                st.success(result["message"])
            else:
                st.error(f"Error: {result.get('message', 'Unknown error')}")
        except Exception as e:
            st.error(f"Failed to copy sheet: {str(e)}")

    # Footer
    st.divider()
    st.markdown("---")
    col1, col2, col3 = st.columns(3)
    with col1:
        st.caption("📊 Excel MCP Server v1.0")
    with col2:
        st.caption("Powered by OpenPyXL & MCP")
    with col3:
        st.caption("License: MIT")


if __name__ == "__main__":
    main()
