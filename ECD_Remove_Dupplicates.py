import pandas as pd
import re

# Load Excel file
df = pd.read_excel("ECD Excluding Home Visits 4 Aug - 14 Aug Clean.xlsx")

# --- Clean up ---
def clean_text(col):
    return (
        col.astype(str)
        .str.replace(r'[*!-]', '', regex=True)  # Remove * and !
        .str.strip()
        .str.replace(r'\s+', ' ', regex=True)  # Replace multiple spaces with one
        .str.title()
    )
def clean_text2(col):
    return (
        col.astype(str)
        .str.replace(r'[*!]', '', regex=True)  # Remove * and !
        .str.strip()
        .str.replace(r'\s+', ' ', regex=True)  # Replace multiple spaces with one
        .str.title()
    )
#df['Full Name'] = clean_text(df['Full Name'])
#df['Sites'] = clean_text2(df['Sites'])
#df['Mentor'] = clean_text(df['Mentor'])
df['Deduplication Status'] = 'Unprocessed'

# --- Identify date columns (match DD MMM YYYY format) ---
date_pattern = r'^\d{2} \w{3} \d{4}$'
date_columns = [col for col in df.columns if re.match(date_pattern, str(col))]

# --- Calculate Total Attendance for all learners ---
df['Total Attendance'] = df[date_columns].apply(lambda row: (row.fillna(0) > 0).sum(), axis=1)

# --- Levenshtein helper ---
def is_one_letter_off(a, b):
    if a == b:
        return True
    if abs(len(a) - len(b)) > 1:
        return False
    if len(a) > len(b):
        a, b = b, a
    if len(a) != len(b):
        for i in range(len(b)):
            if a == b[:i] + b[i+1:]:
                return True
        return False
    diff = sum(1 for x, y in zip(a, b) if x != y)
    return diff == 1

# --- Deduplication by Full Name (1-letter difference) ---
visited = set()
for site, group in df.groupby('Sites'):
    group = group.reset_index()
    for i, row in group.iterrows():
        idx_i = row['index']
        if idx_i in visited:
            continue
        name_i = row['Full Name']
        matches = [idx_i]
        for j, cmp_row in group.iterrows():
            idx_j = cmp_row['index']
            if idx_j == idx_i or idx_j in visited:
                continue
            name_j = cmp_row['Full Name']
            if is_one_letter_off(name_i, name_j):
                matches.append(idx_j)
        match_group = df.loc[matches]
        collapsed_row = match_group.iloc[0].copy()
        collapsed_row[date_columns] = match_group[date_columns].fillna(0).sum()
        collapsed_row['Total Attendance'] = (collapsed_row[date_columns] > 0).sum()
        df.loc[collapsed_row.name] = collapsed_row
        df.loc[collapsed_row.name, 'Deduplication Status'] = 'Kept'
        for idx in matches:
            if idx != collapsed_row.name:
                df.loc[idx, 'Deduplication Status'] = f'Duplicate - Dropped (Matched with index {collapsed_row.name})'
        visited.update(matches)

# --- Save debugging file before filtering ---
#df.to_excel("Scouting_Debug_Full.xlsx", index=False)

# --- Work only with deduplicated (Kept) records ---
df = df[df['Deduplication Status'] == 'Kept'].copy()

if 'Participant ID' in df.columns:
    df = df.sort_values(by='Mentor', na_position='last')
    df = df.groupby('Participant ID', as_index=False).agg({
        #'User ID': 'first',
        'Full Name': 'first',
        'Mentor': 'first',
        'Sites': 'first',
        'Implementing Partner': 'first',
        'YeBoneer': 'first',
        #'Programme/Stream': 'first',
        'Deduplication Status': 'first',
        **{col: 'sum' for col in date_columns}
    })

# --- Recalculate Total Attendance ---
df['Total Attendance'] = df[date_columns].apply(lambda row: (row.fillna(0) > 0).sum(), axis=1)

df.to_excel('ECD Excluding Home Visits 4 Aug - 14 Aug.xlsx')

