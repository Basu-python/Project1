import pandas as pd

FILE_PATH    = r"C:\Basu\analysis\project1_fixed.xlsx"
SOURCE_SHEET = "project1.xlsx"

# ── Load data ──────────────────────────────────────────────
df = pd.read_excel(FILE_PATH, sheet_name=SOURCE_SHEET, engine="openpyxl")
df.columns = df.columns.str.strip()

# ── Analysis 1: Paid Subscription ─────────────────────────
paid_true  = df[df["Paid_Subscription"] == True][["Student_ID", "Major_Category"]].reset_index(drop=True)
paid_false = df[df["Paid_Subscription"] == False][["Student_ID", "Major_Category"]].reset_index(drop=True)

# ── Analysis 2: Burnout Risk Level = Low ──────────────────
burnout_low = df[df["Burnout_Risk_Level"].str.strip() == "Low"][
    ["Student_ID", "Major_Category", "Weekly_GenAI_Hours"]
].reset_index(drop=True)

# ── Analysis 3: Primary Use Case ──────────────────────────
puc_summary = df["Primary_Use_Case"].value_counts().reset_index()
puc_summary.columns = ["Primary_Use_Case", "Count"]
puc_groups = {}
for puc, grp in df.groupby("Primary_Use_Case"):
    puc_groups[puc] = grp[["Student_ID", "Major_Category"]].reset_index(drop=True)

# ── Analysis 4: Prompt Engineering Skill ──────────────────
pes_summary = df["Prompt_Engineering_Skill"].value_counts().reset_index()
pes_summary.columns = ["Skill_Level", "Count"]

# ── Write all to one sheet ────────────────────────────────
with pd.ExcelWriter(FILE_PATH, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:

    current_row = 0

    # ── SECTION 1: Paid Subscription ──────────────────────
    header = pd.DataFrame([["=== SECTION 1: PAID SUBSCRIPTION ==="]])
    header.to_excel(writer, sheet_name="Full_Analysis", startrow=current_row, index=False, header=False)
    current_row += 1

    summary = pd.DataFrame({
        "Category": ["Paid = TRUE", "Paid = FALSE"],
        "Count":    [len(paid_true), len(paid_false)]
    })
    summary.to_excel(writer, sheet_name="Full_Analysis", startrow=current_row, index=False)
    current_row += len(summary) + 2

    pd.DataFrame([["--- Paid = TRUE Students ---"]]).to_excel(
        writer, sheet_name="Full_Analysis", startrow=current_row, index=False, header=False)
    current_row += 1
    paid_true.index = paid_true.index + 1
    paid_true.to_excel(writer, sheet_name="Full_Analysis", startrow=current_row, index=True)
    current_row += len(paid_true) + 2

    pd.DataFrame([["--- Paid = FALSE Students ---"]]).to_excel(
        writer, sheet_name="Full_Analysis", startrow=current_row, index=False, header=False)
    current_row += 1
    paid_false.index = paid_false.index + 1
    paid_false.to_excel(writer, sheet_name="Full_Analysis", startrow=current_row, index=True)
    current_row += len(paid_false) + 2

    # ── SECTION 2: Burnout Risk Level = Low ───────────────
    pd.DataFrame([["=== SECTION 2: BURNOUT RISK LEVEL = LOW ==="]]).to_excel(
        writer, sheet_name="Full_Analysis", startrow=current_row, index=False, header=False)
    current_row += 1

    pd.DataFrame([[f"Total Low Burnout Students: {len(burnout_low)}"]]).to_excel(
        writer, sheet_name="Full_Analysis", startrow=current_row, index=False, header=False)
    current_row += 1

    burnout_low.index = burnout_low.index + 1
    burnout_low.to_excel(writer, sheet_name="Full_Analysis", startrow=current_row, index=True)
    current_row += len(burnout_low) + 2

    # ── SECTION 3: Primary Use Case ───────────────────────
    pd.DataFrame([["=== SECTION 3: PRIMARY USE CASE BREAKDOWN ==="]]).to_excel(
        writer, sheet_name="Full_Analysis", startrow=current_row, index=False, header=False)
    current_row += 1

    puc_summary.to_excel(writer, sheet_name="Full_Analysis", startrow=current_row, index=False)
    current_row += len(puc_summary) + 2

    for puc_name, puc_df in puc_groups.items():
        pd.DataFrame([[f"--- {puc_name} ({len(puc_df)} students) ---"]]).to_excel(
            writer, sheet_name="Full_Analysis", startrow=current_row, index=False, header=False)
        current_row += 1
        puc_df.index = puc_df.index + 1
        puc_df.to_excel(writer, sheet_name="Full_Analysis", startrow=current_row, index=True)
        current_row += len(puc_df) + 2

    # ── SECTION 4: Prompt Engineering Skill ───────────────
    pd.DataFrame([["=== SECTION 4: PROMPT ENGINEERING SKILL LEVELS ==="]]).to_excel(
        writer, sheet_name="Full_Analysis", startrow=current_row, index=False, header=False)
    current_row += 1

    pes_summary.to_excel(writer, sheet_name="Full_Analysis", startrow=current_row, index=False)
    current_row += len(pes_summary) + 2

    for skill in pes_summary["Skill_Level"]:
        skill_df = df[df["Prompt_Engineering_Skill"].str.strip() == skill][
            ["Student_ID", "Major_Category"]
        ].reset_index(drop=True)
        skill_df.index = skill_df.index + 1
        pd.DataFrame([[f"--- {skill} ({len(skill_df)} students) ---"]]).to_excel(
            writer, sheet_name="Full_Analysis", startrow=current_row, index=False, header=False)
        current_row += 1
        skill_df.to_excel(writer, sheet_name="Full_Analysis", startrow=current_row, index=True)
        current_row += len(skill_df) + 2

        print(df.shape)
print(df.head(2))

print("✅ Done! 'Full_Analysis' sheet written successfully.")