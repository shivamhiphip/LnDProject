import pandas as pd

# Load the file
file_path = "export - 2026-01-12T134405.573.xlsx"
df = pd.read_excel(file_path)

# Ensure attachments column exists
if "Attachments" not in df.columns:
    raise ValueError("Column 'attachments' not found in Excel file")

# List to store expanded rows
expanded_rows = []

for _, row in df.iterrows():
    attachments = str(row["Attachments"])

    # If empty or NaN, keep row as-is
    if attachments.strip().lower() in ["nan", "none", ""]:
        expanded_rows.append(row)
        continue

    # Split by comma
    images = [img.strip() for img in attachments.split(",") if img.strip()]

    # Create a new row for each image
    for img in images:
        new_row = row.copy()
        new_row["Attachments"] = img
        expanded_rows.append(new_row)

# Create new dataframe
new_df = pd.DataFrame(expanded_rows)

# Clean Item_Name column: remove ? and replace . and / with ,
if "Item_Name" in new_df.columns:
    new_df["Item_Name"] = new_df["Item_Name"].astype(str).str.replace("?", "", regex=False)
    new_df["Item_Name"] = new_df["Item_Name"].str.replace(".", ",", regex=False)
    new_df["Item_Name"] = new_df["Item_Name"].str.replace("/", ",", regex=False)

# Save output
output_path = "export_separated.xlsx"
new_df.to_excel(output_path, index=False)

print("Done!")
print("Output file saved as:", output_path)
