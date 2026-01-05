from openpyxl import load_workbook
import pandas as pd

# Load the workbook in data-only mode to get calculated values
wb = load_workbook(filename='C:\\Users\\admin\\Documents\\Visual Studio Projects\\MCP_LangGraph_Streamlit\\Fusion_Automation_Testing.xlsx', data_only=True)
sheet = wb['Summary'] # or specify sheet name: wb['SheetName']

# Convert the sheet data into a list of lists, then into a DataFrame
data = sheet.values
cols = list(next(data)[0:])  # Get column headers from the first row

# Ensure column names are strings and make them unique (required for orient='records')
def make_unique_columns(cols):
    counts = {}
    new_cols = []
    for c in cols:
        # Normalize None or empty headers
        if c is None:
            c = ""
        c = str(c)
        if c in counts:
            counts[c] += 1
            new_cols.append(f"{c}_{counts[c]}")
        else:
            counts[c] = 0
            new_cols.append(c)
    return new_cols

unique_cols = make_unique_columns(cols)
df = pd.DataFrame(data, columns=unique_cols)

# Convert DataFrame to JSON
json_output = df.to_json(orient='records', indent=4)
with open('df.json', 'w', encoding='utf-8') as f:
    f.write(json_output)

