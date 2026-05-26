import pandas as pd
from openpyxl import load_workbook

# Read Excel file
df = pd.read_excel(
    "project1_fixed.xlsx",
    engine="openpyxl"
)

print(df.head())

# Average calculations
avg_anxiety = df["Anxiety_Level_During_Exams"].mean()

avg_skill = df["Skill_Retention_Score"].mean()

avg_post_sem = df["Post_Semester_GPA"].mean()

# Paid subscribers rows
paid_users = df[
    df["Paid_Subscription"] == True
][
    ["Student_ID", "Paid_Subscription"]
]

print(paid_users)

# Students with Weekly_GenAI_Hours less than 10
low_ai_users = df[
    df["Weekly_GenAI_Hours"] < 10
][
    ["Student_ID", "Weekly_GenAI_Hours"]
]

print(low_ai_users)

# High burnout students
high_burnout_students = df[
    df["Burnout_Risk_Level"] == "High"
][
    [
        "Student_ID",
        "Major_Category",
        "Weekly_GenAI_Hours",
        "Burnout_Risk_Level"
    ]
]

print(high_burnout_students)

# Load workbook
book = load_workbook("project1_fixed.xlsx")

# Select Sheet1
sheet = book["Sheet1"]

# Starting row
start_row = sheet.max_row + 3

# Title
sheet.cell(row=start_row, column=1).value = "High Burnout Students"

# Column headings
columns = [
    "Student_ID",
    "Major_Category",
    "Weekly_GenAI_Hours",
    "Burnout_Risk_Level"
]

for col_num, column_title in enumerate(columns, 1):
    sheet.cell(
        row=start_row + 1,
        column=col_num
    ).value = column_title

# Data rows
for row_num, row_data in enumerate(
    high_burnout_students.values,
    start_row + 2
):
    for col_num, cell_value in enumerate(row_data, 1):
        sheet.cell(
            row=row_num,
            column=col_num
        ).value = cell_value

# Save workbook
book.save("project1_fixed.xlsx")

print("Data added in same sheet successfully")