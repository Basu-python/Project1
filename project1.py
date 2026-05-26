import pandas as pd

# Read Excel file
df = pd.read_excel(
    "project1_fixed.xlsx",
    engine="openpyxl"
)

print(df.head())

# Calculations
avg_anxiety = df["Anxiety_Level_During_Exams"].mean()

avg_skill = df["Skill_Retention_Score"].mean()

avg_post_sem = df["Post_Semester_GPA"].mean()

paid_users = df["Paid_Subscription"].sum()

paid_count = df["Paid_Subscription"].sum()

paid_users = df[df["Paid_Subscription"] == True][
    ["Student_ID", "Paid_Subscription"]
]

print(paid_users)

low_ai_users =df[df["Weekly_GenAI_Hours"]<10][
    ["Student_ID","Weekly_GenAI_Hours"]
]

print(low_ai_users)

high_burnout_students=df[df["Burnout_Risk_Level"] == "High"][
    
        ["Student_ID","Burnout_Risk_Level"]



]

print(high_burnout_students)

high_burnout = len(
    df[df["Burnout_Risk_Level"] == "High"]
)

# Create result table
results = {
    "Metric": [
        "Average Anxiety Level",
        "Average Skill Retention",
        "Average Post Semester GPA",
        "Paid Subscribers",
        "High Burnout Students"
    ],

    "Value": [
        avg_anxiety,
        avg_skill,
        avg_post_sem,
        paid_count,
        high_burnout
    ]
}

results_df = pd.DataFrame(results)

print(results_df)

with pd.ExcelWriter(
    "project1_fixed.xlsx",
    engine="openpyxl",
    mode="a",
    if_sheet_exists="replace"
) as writer:
    results_df.to_excel(
        writer,
        sheet_name="Summary",   # ← change this to any name you want
        index=False
    )

print("\n Summary sheet added successfully")