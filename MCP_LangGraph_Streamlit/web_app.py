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

# Load .env file
load_dotenv()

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
file_path=r"C:\Users\velur\Desktop\Selenium-Python\Emp2Term.xlsx"


async def run_mcp_query(user_input):
    # Get keys from environment variables
    openai_key = os.getenv("OPENAI_API_KEY")
    print(openai_key)
    # Model (using free tier OpenAI model here)
    model = ChatOpenAI(model="gpt-4o-mini", api_key=openai_key)

    # MCP Client via HTTP
    client = MultiServerMCPClient(
        {
            "test_Automation": {
                "transport": "streamable_http",
                #"url": "http://127.0.0.1:8000/mcp" 
                "url": "http://0.0.0.0:8050/mcp" # your MCP server URL
            }
        }
    )
 
    tools = await client.get_tools()
    model_with_tools = model.bind_tools(tools)
    tool_node = ToolNode(tools)

    def should_continue(state: MessagesState):
        messages = state["messages"]
        last_message = messages[-1]
        if last_message.tool_calls:
            return "tools"
        return END

    async def call_model(state: MessagesState):
        messages = state["messages"]
        response = await model_with_tools.ainvoke(messages)
        return {"messages": [response]}

    # LangGraph pipeline
    builder = StateGraph(MessagesState)
    builder.add_node("call_model", call_model)
    builder.add_node("tools", tool_node)
    builder.add_edge(START, "call_model")
    builder.add_conditional_edges("call_model", should_continue)
    builder.add_edge("tools", "call_model")

    graph = builder.compile()
    result = await graph.ainvoke({"messages": [{"role": "user", "content": user_input}]})

    # Extract last message text
    last_msg = result["messages"][-1].content
    return last_msg if isinstance(last_msg, str) else str(last_msg)


def main():
    st.set_page_config(page_title="MCP Math Chat", page_icon="Avalon Logo.ico")
    st.title("Avalon Tool(Streamlit)")
    st.info("Type input in chat to run the script like for Eg:'Run HCM Employee Creation Automation Script '")
    user_input = st.text_input("Run Automation script")
    if st.button("Send") and user_input.strip():
        with st.spinner("Running..."):
            answer = asyncio.run(run_mcp_query(user_input))
            st.success(answer)
            
            # Example: Convert existing workbook to bytes
            # Option 1: From loaded workbook object
            wb = openpyxl.load_workbook('your_file.xlsx')
            excel_bytes = workbook_to_bytes(wb)
            
            # Option 2: From file path
            # excel_bytes = excel_file_to_bytes('your_file.xlsx')
            
            # Then create download button:
            st.download_button(
                 label="📥 Download Excel File",
                 data=excel_bytes,
                file_name=f"report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )


if __name__ == "__main__":
    main()
