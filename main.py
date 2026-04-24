import pandas as pd

# Input CSV / Excel file path
input_file = "data.csv"   # change file name if needed
output_file = "interview_wise_output.xlsx"

# Load data
df = pd.read_csv(input_file)   # use pd.read_excel() if Excel file

# Check if interview_id column exists
if "interview_id" not in df.columns:
    raise ValueError("Column 'interview_id' not found in file")

# Create Excel writer
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    
    # Group data by interview_id
    for interview_id, group in df.groupby("interview_id"):
        sheet_name = str(interview_id)[:31]   # Excel sheet name max 31 chars
        group.to_excel(writer, sheet_name=sheet_name, index=False)

print(f"Data successfully saved into {output_file}")