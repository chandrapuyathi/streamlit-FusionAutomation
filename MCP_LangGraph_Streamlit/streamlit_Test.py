import asyncio
import streamlit as st
from langchain_mcp_adapters.client import MultiServerMCPClient
from langchain.chat_models import init_chat_model
from langchain_openai import ChatOpenAI
from langgraph.graph import StateGraph, MessagesState, START, END
from langgraph.prebuilt import ToolNode
import os
from dotenv import load_dotenv
import openpyxl
from io import BytesIO
from datetime import datetime


def workbook_to_bytes(workbook):
    """
    Convert an existing openpyxl workbook to bytes.
    
    Args:
        workbook: openpyxl.Workbook object
        
    Returns:
        bytes: Excel file as bytes
    """
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return output.getvalue()
#file_path=r"C:\Users\velur\Desktop\Selenium-Python\Emp2Term.xlsx"
file_path="C:\\Users\\admin\\Documents\\Visual Studio Projects\\MCP_Server\\Excel_Files\\Emp2Term.xlsx"
def excel_file_to_bytes(file_path):
    """
    Convert an Excel file from disk to bytes.
    
    Args:
        file_path: path to Excel file
        
    Returns:
        bytes: Excel file as bytes
    """
    with open(file_path, 'rb') as f:
        return f.read()

def streamlit_app():    
    st.set_page_config(page_title="MCP Math Chat", page_icon="Avalon Logo.ico")
    st.title("Avalon Tool(Streamlit)")
    st.info("Click the button below to generate and download the Excel file:")
    
    # Initialize session state
    if 'excel_bytes' not in st.session_state:
        st.session_state.excel_bytes = None
    
    # Button to generate/load Excel
    if st.button("Generate Excel Report"):
        try:
            # Load and convert workbook
            wb = openpyxl.load_workbook(file_path)
            st.session_state.excel_bytes = workbook_to_bytes(wb)
            st.success("✅ Excel file ready for download!")
        except Exception as e:
            st.error(f"❌ Error generating Excel: {str(e)}")
            st.session_state.excel_bytes = None
    
    # Show download button only when excel_bytes is available
    if st.session_state.excel_bytes is not None:
        st.download_button(
            label="📥 Download Excel File",
            data=st.session_state.excel_bytes,
            file_name=f"report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ) 
    
if __name__ == "__main__":
    streamlit_app()    