import pandas as pd
import re

# --- Helper Function: Clean Text Column ---
def clean_text(col):
    return (
        col.astype(str)
        .str.replace(r'[*!-]', '', regex=True)
        .str.strip()
        .str.replace(r'\s+', ' ', regex=True)
        .str.title()
    )
def clean_text2(col):
    return (
        col.astype(str)
        .str.replace(r'[*!]', '', regex=True)
        .str.strip()
        .str.replace(r'\s+', ' ', regex=True)
        .str.title()
    )
# --- Load Excel file ---
df = pd.read_excel("ECD 15 Aug Sites.xlsx")  # Replace with actual filename

# --- Add Full Name ---
df["Full Name"] = (
    df["First Name"].astype(str).str.strip() + " " + df["Last Name"].astype(str).str.strip()
)
df["Full Name"] = clean_text(df["Full Name"])

# --- Clean 'Sites' column ---
if "Sites" in df.columns:
    df["Sites Clean"] = df["Sites"].astype(str).str.replace(r'\[\d+\]', '', regex=True).str.strip()
df["Sites Clean"] = df["Sites"].astype(str).str.replace(r'\s*\[\d+\]', '', regex=True).str.strip()

# --- Extract Program Info ---
def extract_program_info(value):
    if pd.isna(value):
        return pd.Series([None, None, None])
    parts = re.split(r'\s*-\s*', value)
    if len(parts) != 2:
        return pd.Series([None, None, None])
    left = parts[0].strip()
    mentor = parts[1].strip()
    left_parts = left.split()
    if len(left_parts) < 2:
        return pd.Series([left, None, mentor])
    program_name = left_parts[0]
    implementing_partner = " ".join(left_parts[1:])
    return pd.Series([program_name, implementing_partner, mentor])

df[['Program Name Clean', 'Implementing Partner', 'Mentor']] = df['Program Name'].apply(extract_program_info)

# --- Clean YeBoneer column ---
if "YeBoneer" in df.columns:
    df["YeBoneer Clean"] = clean_text(df["YeBoneer"])
df["Sites Clean"] = clean_text2(df["Sites Clean"])
df["Mentor"] = clean_text(df["Mentor"])

# --- Save to new Excel file (optional) ---
df.to_excel("ECD Excluding Home Visits 4 Aug - 14 Aug Clean.xlsx", index=False)
print("Done...")