import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


FILE_PATH = r"C:\Basu\analysis\project1_fixed.xlsx"   # ← change to your file path
SOURCE_SHEET = "project1.xlsx"

# 1. LOAD DATA
df = pd.read_excel(FILE_PATH, sheet_name=SOURCE_SHEET)
df.columns = df.columns.str.strip()


col_map = {c.lower().replace(" ", "_").replace("-", "_"): c for c in df.columns}

def get_col(name):
    key = name.lower().replace(" ", "_").replace("-", "_")
    if key not in col_map:
        raise KeyError(f"Could not find column '{name}'. Available: {list(df.columns)}")
    return col_map[key]

COL_STUDENT_ID   = get_col("Student_ID")
COL_MAJOR        = get_col("Major_Category")
COL_PAID         = get_col("Paid_Subscription")
COL_BURNOUT      = get_col("Burnout_Risk_Level")
COL_WEEKLY_HOURS = get_col("Weekly_GenAI_Hours")
COL_PRIMARY_USE  = get_col("Primary_Use_Case")
COL_PROMPT_SKILL = get_col("Prompt_Engineering_Skill")

print("Columns detected successfully:")
print(f"  Student ID     : {COL_STUDENT_ID}")
print(f"  Major          : {COL_MAJOR}")
print(f"  Paid Sub       : {COL_PAID}")
print(f"  Burnout        : {COL_BURNOUT}")
print(f"  Weekly Hours   : {COL_WEEKLY_HOURS}")
print(f"  Primary Use    : {COL_PRIMARY_USE}")
print(f"  Prompt Skill   : {COL_PROMPT_SKILL}")



paid_true  = df[df[COL_PAID] == True][[COL_STUDENT_ID, COL_MAJOR]].reset_index(drop=True)
paid_false = df[df[COL_PAID] == False][[COL_STUDENT_ID, COL_MAJOR]].reset_index(drop=True)
paid_summary = pd.DataFrame({
    "Category": ["Paid Subscription = TRUE", "Paid Subscription = FALSE"],
    "Count":    [len(paid_true), len(paid_false)],
})


burnout_low = df[df[COL_BURNOUT].astype(str).str.strip() == "Low"][
    [COL_STUDENT_ID, COL_MAJOR, COL_WEEKLY_HOURS]
].reset_index(drop=True)


puc_groups = {}
for puc, grp in df.groupby(COL_PRIMARY_USE):
    puc_groups[puc] = grp[[COL_STUDENT_ID, COL_MAJOR]].reset_index(drop=True)
puc_summary = df[COL_PRIMARY_USE].value_counts().reset_index()
puc_summary.columns = ["Primary_Use_Case", "Count"]


pes_summary = df[COL_PROMPT_SKILL].value_counts().reset_index()
pes_summary.columns = ["Skill_Level", "Count"]



HDR_FILL   = PatternFill("solid", start_color="1F4E79")
HDR_FONT   = Font(bold=True, color="FFFFFF", size=11, name="Arial")
SEC_FILL   = PatternFill("solid", start_color="2E75B6")
SEC_FONT   = Font(bold=True, color="FFFFFF", size=12, name="Arial")
TBL_FILL_A = PatternFill("solid", start_color="D6E4F0")
TBL_FILL_B = PatternFill("solid", start_color="FFFFFF")
BODY_FONT  = Font(name="Arial", size=10)
TITLE_FONT = Font(bold=True, color="1F4E79", size=14, name="Arial")
thin   = Side(style="thin", color="B0B0B0")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

def set_col_width(ws, col, width):
    ws.column_dimensions[get_column_letter(col)].width = width

def write_section_header(ws, row, text, span=4):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    cell = ws.cell(row=row, column=1, value=text)
    cell.fill = SEC_FILL
    cell.font = SEC_FONT
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 22
    return row + 1

def write_table_header(ws, row, headers):
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[row].height = 18
    return row + 1

def write_note(ws, row, text, span=5):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(italic=True, color="595959", name="Arial", size=9)
    cell.alignment = Alignment(wrap_text=True)
    ws.row_dimensions[row].height = 14
    return row + 1

def write_summary_row(ws, row, values, idx):
    fill = TBL_FILL_A if idx % 2 == 0 else TBL_FILL_B
    for c, val in enumerate(values, 1):
        cell = ws.cell(row=row, column=c, value=val)
        cell.fill = fill
        cell.font = BODY_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = border

def write_student_row(ws, row, num, student_id, major, extra=None, idx=0):
    fill = TBL_FILL_A if idx % 2 == 0 else TBL_FILL_B
    values = [num, student_id, major] + ([extra] if extra is not None else [])
    for c, val in enumerate(values, 1):
        cell = ws.cell(row=row, column=c, value=val)
        cell.fill = fill
        cell.font = BODY_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = border

wb = load_workbook(FILE_PATH)
if "Analysis" in wb.sheetnames:
    del wb["Analysis"]
ws = wb.create_sheet("Analysis")

ws.merge_cells("A1:F1")
title = ws["A1"]
title.value = "Student GenAI Usage – Comprehensive Analysis Report"
title.font = TITLE_FONT
title.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 30

ws.merge_cells("A2:F2")
sub = ws["A2"]
sub.value = f"Source: {SOURCE_SHEET}   |   Total Records: {len(df)}"
sub.font = Font(italic=True, color="595959", name="Arial", size=9)
sub.alignment = Alignment(horizontal="center")
ws.row_dimensions[2].height = 14

row = 4

# SECTION 1 – Paid Subscription Summary

row = write_section_header(ws, row, "SECTION 1 – Paid Subscription Summary", span=3)
row = write_note(ws, row, "Overall count of students who have or have not paid for a subscription.")
row = write_table_header(ws, row, ["Category", "Count", "% of Total"])
for i, (_, r) in enumerate(paid_summary.iterrows()):
    pct = r["Count"] / len(df) * 100
    write_summary_row(ws, row, [r["Category"], r["Count"], f"{pct:.1f}%"], i)
    row += 1
row += 1

# TRUE list
row = write_section_header(ws, row, f"  → Paid Subscription = TRUE  ({len(paid_true)} students)", span=3)
row = write_table_header(ws, row, ["#", "Student ID", "Major Category"])
for i, (_, r) in enumerate(paid_true.iterrows(), 1):
    write_student_row(ws, row, i, r[COL_STUDENT_ID], r[COL_MAJOR], idx=i)
    row += 1
row += 1

# FALSE list
row = write_section_header(ws, row, f"  → Paid Subscription = FALSE  ({len(paid_false)} students)", span=3)
row = write_table_header(ws, row, ["#", "Student ID", "Major Category"])
for i, (_, r) in enumerate(paid_false.iterrows(), 1):
    write_student_row(ws, row, i, r[COL_STUDENT_ID], r[COL_MAJOR], idx=i)
    row += 1
row += 1

# SECTION 2 – Burnout Risk Level = Low

row = write_section_header(ws, row, f"SECTION 2 – Burnout Risk Level = LOW  ({len(burnout_low)} students)", span=4)
row = write_note(ws, row, "All students with Burnout_Risk_Level = 'Low', with their Student ID, Major, and Weekly GenAI Hours.")
row = write_table_header(ws, row, ["#", "Student ID", "Major Category", "Weekly GenAI Hours"])
for i, (_, r) in enumerate(burnout_low.iterrows(), 1):
    write_student_row(ws, row, i, r[COL_STUDENT_ID], r[COL_MAJOR], extra=r[COL_WEEKLY_HOURS], idx=i)
    row += 1
row += 1

# SECTION 3 – Primary Use Case Breakdown

row = write_section_header(ws, row, "SECTION 3 – Primary Use Case Breakdown", span=3)
row = write_note(ws, row, "Count per use-case type, followed by the full student list for each type.")
row = write_table_header(ws, row, ["Primary Use Case", "Count", "% of Total"])
for i, (_, r) in enumerate(puc_summary.iterrows()):
    pct = r["Count"] / len(df) * 100
    write_summary_row(ws, row, [r["Primary_Use_Case"], r["Count"], f"{pct:.1f}%"], i)
    row += 1
row += 1

for puc_name, puc_df in puc_groups.items():
    row = write_section_header(ws, row, f"  → {puc_name}  ({len(puc_df)} students)", span=3)
    row = write_table_header(ws, row, ["#", "Student ID", "Major Category"])
    for i, (_, r) in enumerate(puc_df.iterrows(), 1):
        write_student_row(ws, row, i, r[COL_STUDENT_ID], r[COL_MAJOR], idx=i)
        row += 1
    row += 1

#  – Prompt Engineering Skill

row = write_section_header(ws, row, "SECTION 4 – Prompt Engineering Skill Levels", span=3)
row = write_note(ws, row, "Count of Beginner, Intermediate, and Advanced students, with full student lists per level.")
row = write_table_header(ws, row, ["Skill Level", "Count", "% of Total"])
for i, (_, r) in enumerate(pes_summary.iterrows()):
    pct = r["Count"] / len(df) * 100
    write_summary_row(ws, row, [r["Skill_Level"], r["Count"], f"{pct:.1f}%"], i)
    row += 1
row += 1

for skill_val in pes_summary["Skill_Level"]:
    skill_df = df[df[COL_PROMPT_SKILL].astype(str).str.strip() == skill_val][
        [COL_STUDENT_ID, COL_MAJOR]
    ].reset_index(drop=True)
    row = write_section_header(ws, row, f"  → {skill_val}  ({len(skill_df)} students)", span=3)
    row = write_table_header(ws, row, ["#", "Student ID", "Major Category"])
    for i, (_, r) in enumerate(skill_df.iterrows(), 1):
        write_student_row(ws, row, i, r[COL_STUDENT_ID], r[COL_MAJOR], idx=i)
        row += 1
    row += 1

# ─────────────────────────────────────────
# 5. COLUMN WIDTHS & FREEZE
# ─────────────────────────────────────────
set_col_width(ws, 1, 6)
set_col_width(ws, 2, 14)
set_col_width(ws, 3, 36)
set_col_width(ws, 4, 22)
set_col_width(ws, 5, 14)
ws.freeze_panes = "A4"

# ─────────────────────────────────────────
# 6. SAVE
# ─────────────────────────────────────────
wb.save(FILE_PATH)
print(f"\n Done! 'Analysis' sheet written to: {FILE_PATH}")