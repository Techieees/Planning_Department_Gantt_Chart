#This code has been written by Florian Demir
#This code has been written for Planning Department

import pandas as pd

# === 1. Read the excel file
file_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\Planning Department\Pegasus 3 wbs codes.xlsx"  # Input folder
xls = pd.ExcelFile(file_path)
sheet1_df = xls.parse("Sheet1")

# === 2. Only take important columns (all data + WBS structure) ===
df = sheet1_df[['Activity ID', 'Activity Name', 'WBS Path', 'WBS Name', 'Start', 'Finish',
                'Original Duration', 'Total Float', 'Budgeted Labor Units', 'Remaining Labor Units',
                'Schedule % Complete', 'Performance % Complete', 'Duration % Complete',
                'Schedule Performance Index', 'Schedule Performance Index - Labor Units']].copy()

# === 3. Filter bo WBS Path ===
df = df.dropna(subset=['WBS Path'])

# === 4. Add Hiearchy level (Indent Level)  ===
df['Indent Level'] = df['WBS Path'].apply(lambda x: str(x).count('.') + 1)

# === 5. Generate WBS_Level_1 → WBS_Level_10 rows ===
for i in range(1, 11):
    df[f'WBS_Level_{i}'] = df['WBS Path'].apply(
        lambda x: str(x).split('.')[i-1] if len(str(x).split('.')) >= i else None
    )

# === 6. Column order (sort) ===
ordered_columns = ['Activity ID', 'Activity Name', 'WBS Path', 'WBS Name', 'Start', 'Finish',
                   'Original Duration', 'Total Float', 'Budgeted Labor Units', 'Remaining Labor Units',
                   'Schedule % Complete', 'Performance % Complete', 'Duration % Complete',
                   'Schedule Performance Index', 'Schedule Performance Index - Labor Units',
                   'Indent Level'] + [f'WBS_Level_{i}' for i in range(1, 11)]

df = df[ordered_columns]


# === 7. Save as an excel file ===
output_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\Planning Department\Full_Gantt_Data_With_Hierarchy.xlsx"
df.to_excel(output_path, index=False)

print(f"New Excel file has been created: {output_path}")