# MSBA_smoking_stats.py
# Simplified significance testing for smoking intervention:
# - Overall (all smokers): paired t-tests (pre vs post)
# - Intervention vs Control: Welch t-tests on change scores
# - Job-level breakdown for both
# Exports results to JSON and Excel.

import os
import json
import pandas as pd
import numpy as np
from scipy import stats

# ------------------------------
# Settings (update only if you move files)
# ------------------------------
FILE_PATH = r"C:\Users\liula\Documents\Tableau\Python project - MSBA\MSBA-project\BSR Data Set 2025 Revision.xlsx"
SHEET = "BSR Data"  # <— required; was missing in your last run
SMOKING_FLAG_COL = "Pre: Smoking"
GROUP_COL = "Smoking intervention (Y=1,N=0)"
JOB_LEVEL_COL = "Employee Level"

# Output files in the same project folder
OUTPUT_DIR = r"C:\Users\liula\Documents\Tableau\Python project - MSBA\MSBA-project"
JSON_OUT = os.path.join(OUTPUT_DIR, "smoking_stats_results.json")
XLSX_OUT = os.path.join(OUTPUT_DIR, "smoking_stats_results.xlsx")

# ------------------------------
# Helpers
# ------------------------------
def mean_of_existing(df: pd.DataFrame, substrings):
    """Row-wise mean over all columns containing any of the given substrings.
    If none exist, returns NaN."""
    cols = [c for c in df.columns if any(s in c for s in substrings)]
    return df[cols].mean(axis=1) if cols else pd.Series(np.nan, index=df.index)

def paired_test(df: pd.DataFrame, pre_col: str, post_col: str, label: str):
    """Paired t-test (pre vs post). Returns dict with N, means, diff, t, p or None if N<3."""
    paired = df[[pre_col, post_col]].dropna()
    if len(paired) < 3:
        return None
    t_stat, p_val = stats.ttest_rel(paired[pre_col], paired[post_col])
    return {
        "Unit": label,
        "N": int(len(paired)),
        "Pre_Mean": float(paired[pre_col].mean()),
        "Post_Mean": float(paired[post_col].mean()),
        "Mean_Diff": float(paired[post_col].mean() - paired[pre_col].mean()),
        "t": float(t_stat),
        "p": float(p_val)
    }

def welch_test(change_int: pd.Series, change_ctrl: pd.Series, label: str):
    """Welch two-sample t-test (unequal variances) on change scores."""
    a = change_int.dropna()
    b = change_ctrl.dropna()
    if len(a) < 3 or len(b) < 3:
        return None
    t_stat, p_val = stats.ttest_ind(a, b, equal_var=False)
    return {
        "Unit": label,
        "N_Intervention": int(len(a)),
        "N_Control": int(len(b)),
        "Intervention_MeanChange": float(a.mean()),
        "Control_MeanChange": float(b.mean()),
        "Mean_Diff": float(a.mean() - b.mean()),
        "t": float(t_stat),
        "p": float(p_val)
    }

def pretty_print(title: str, df: pd.DataFrame):
    print(f"\n=== {title} ===")
    if df is None or df.empty:
        print("No results.")
        return
    to_show = df.copy()
    for col in to_show.columns:
        if to_show[col].dtype.kind in "fc":
            to_show[col] = to_show[col].astype(float).round(4)
    print(to_show.to_string(index=False))
    sig = to_show[to_show["p"] < 0.05]
    if not sig.empty:
        print("\n-- Significant (p < 0.05) --")
        print(sig.to_string(index=False))

# ------------------------------
# Load data
# ------------------------------
if not os.path.exists(FILE_PATH):
    raise FileNotFoundError(f"Could not find Excel file at:\n{FILE_PATH}")

df = pd.read_excel(FILE_PATH, sheet_name=SHEET)

# ------------------------------
# Build pre/post composites (Likert averages)
# ------------------------------
df["Pre_Engagement"]   = mean_of_existing(df, ["Pre Engagement"])
df["Post_Engagement"]  = mean_of_existing(df, ["Post Engagement"])

df["Pre_Satisfaction"] = mean_of_existing(df, ["Pre Satisfaction"])
df["Post_Satisfaction"]= mean_of_existing(df, ["Post Satisfaction"])

df["Pre_Intention"]    = mean_of_existing(df, ["Pre Intention"])
df["Post_Intention"]   = mean_of_existing(df, ["Post Intention"])

# ------------------------------
# Focus on smokers only
# ------------------------------
if SMOKING_FLAG_COL not in df.columns:
    raise KeyError(f"Column '{SMOKING_FLAG_COL}' not found in the sheet '{SHEET}'.")
smokers = df[df[SMOKING_FLAG_COL] > 0].copy()

# Compute change scores
smokers["Δ_Engagement"]   = smokers["Post_Engagement"]  - smokers["Pre_Engagement"]
smokers["Δ_Satisfaction"] = smokers["Post_Satisfaction"] - smokers["Pre_Satisfaction"]
smokers["Δ_Intention"]    = smokers["Post_Intention"]   - smokers["Pre_Intention"]

# ------------------------------
# 1) OVERALL (all smokers): Paired t-tests (pre vs post)
# ------------------------------
overall_paired_rows = []
for outcome, (pre_col, post_col) in {
    "Engagement":   ("Pre_Engagement",  "Post_Engagement"),
    "Satisfaction": ("Pre_Satisfaction","Post_Satisfaction"),
    "Intention":    ("Pre_Intention",   "Post_Intention"),
}.items():
    res = paired_test(smokers, pre_col, post_col, outcome)
    if res: overall_paired_rows.append(res)
overall_paired_df = pd.DataFrame(overall_paired_rows)

# ------------------------------
# 2) OVERALL (Intervention vs Control): Welch tests on change scores
# ------------------------------
if GROUP_COL not in smokers.columns:
    raise KeyError(f"Column '{GROUP_COL}' not found in the sheet '{SHEET}'.")

overall_group_rows = []
for outcome, delta_col in {
    "Engagement":   "Δ_Engagement",
    "Satisfaction": "Δ_Satisfaction",
    "Intention":    "Δ_Intention",
}.items():
    int_change  = smokers.loc[smokers[GROUP_COL] == 1, delta_col]
    ctrl_change = smokers.loc[smokers[GROUP_COL] == 0, delta_col]
    res = welch_test(int_change, ctrl_change, outcome)
    if res: overall_group_rows.append(res)
overall_group_df = pd.DataFrame(overall_group_rows)

# ------------------------------
# 3) JOB-LEVEL BREAKDOWN
# ------------------------------
if JOB_LEVEL_COL not in smokers.columns:
    raise KeyError(f"Column '{JOB_LEVEL_COL}' not found in the sheet '{SHEET}'.")

jl_paired_rows = []
jl_group_rows = []

for jl, sub in smokers.groupby(JOB_LEVEL_COL):
    # Paired within level
    for outcome, (pre_col, post_col) in {
        "Engagement":   ("Pre_Engagement",  "Post_Engagement"),
        "Satisfaction": ("Pre_Satisfaction","Post_Satisfaction"),
        "Intention":    ("Pre_Intention",   "Post_Intention"),
    }.items():
        res = paired_test(sub, pre_col, post_col, f"{outcome} | {jl}")
        if res: jl_paired_rows.append(res)

    # Welch within level: Intervention vs Control on change
    for outcome, delta_col in {
        "Engagement":   "Δ_Engagement",
        "Satisfaction": "Δ_Satisfaction",
        "Intention":    "Δ_Intention",
    }.items():
        int_change  = sub.loc[sub[GROUP_COL] == 1, delta_col]
        ctrl_change = sub.loc[sub[GROUP_COL] == 0, delta_col]
        res = welch_test(int_change, ctrl_change, f"{outcome} | {jl}")
        if res: jl_group_rows.append(res)

joblevel_paired_df = pd.DataFrame(jl_paired_rows)
joblevel_group_df = pd.DataFrame(jl_group_rows)

# ------------------------------
# Print quick console summary
# ------------------------------
pretty_print("OVERALL (All Smokers) — Paired Pre vs Post", overall_paired_df)
pretty_print("OVERALL (Intervention vs Control) — Welch on Change", overall_group_df)
pretty_print("JOB LEVEL — Paired (All Smokers within Level)", joblevel_paired_df)
pretty_print("JOB LEVEL — Intervention vs Control (Welch on Change within Level)", joblevel_group_df)

# ------------------------------
# Export to JSON
# ------------------------------
payload = {
    "overall_paired": overall_paired_df.to_dict(orient="records"),
    "overall_group": overall_group_df.to_dict(orient="records"),
    "joblevel_paired": joblevel_paired_df.to_dict(orient="records"),
    "joblevel_group": joblevel_group_df.to_dict(orient="records"),
}
with open(JSON_OUT, "w", encoding="utf-8") as f:
    json.dump(payload, f, ensure_ascii=False, indent=2)

# ------------------------------
# Export to Excel (multi-sheet)
# ------------------------------
with pd.ExcelWriter(XLSX_OUT) as writer:  # let pandas pick an engine you have installed
    overall_paired_df.to_excel(writer, sheet_name="Overall_Paired", index=False)
    overall_group_df.to_excel(writer, sheet_name="Overall_Group", index=False)
    joblevel_paired_df.to_excel(writer, sheet_name="JobLevel_Paired", index=False)
    joblevel_group_df.to_excel(writer, sheet_name="JobLevel_Group", index=False)

print(f"\nSaved JSON to:  {JSON_OUT}")
print(f"Saved Excel to: {XLSX_OUT}")
