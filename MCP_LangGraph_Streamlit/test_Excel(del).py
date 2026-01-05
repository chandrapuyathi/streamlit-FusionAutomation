def summarysheet_markdown(excel_path: str):
    """
    Executes the Fusion Automation script and extracts data from the 'Summary' 
    sheet of the generated Excel file.
    """
    try:
       

        # 2. Locate the Excel File
        # Ensure you point to the actual output path defined in your script
        file_path = excel_path
        
        if not os.path.exists(file_path):
            return "Error: Excel file was not generated."

        # 3. Read the 'Summary' Sheet
        # use 'engine=openpyxl' for .xlsx files
        df = pd.read_excel(file_path, sheet_name='Summary')

        if df.empty:
            return "The Summary sheet is empty. No data available for analysis."

        # 4. Convert to a format the LLM can understand (JSON or Markdown)
        summary_data = df.to_markdown(index=False)
        return f"Fusion Script Completed Successfully. Here is the Summary Sheet data:\n\n{summary_data}"

    except Exception as e:
        return f"An unexpected error occurred: {str(e)}"   

path = r"C:\Users\admin\Documents\Visual Studio Projects\MCP_LangGraph_Streamlit\Fusion_Automation.xlsx"
summarysheet_markdown(path)   