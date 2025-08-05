
import pandas as pd
import re
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
from openpyxl import Workbook
from datetime import datetime
import numpy as np

# Timestamp
timestamp_str = datetime.now().strftime("%m-%d-%Y_%H-%M-%S")

# Paths
input_excel = "Export-Project-Listings-FINAL_v2.xlsx"
rules_csv = "text_replacement_rules.csv"
output_excel = f"final_District_file_{timestamp_str}.xlsx"

#Log File
log_file = f"qc_change_log_{timestamp_str}.csv"

# Initialize log file with headers
with open(log_file, 'w', encoding='utf-8') as f:
    f.write("timestamp,district,ccsj,csj,column,original,updated\n")

# Load data and rules
df = pd.read_excel(input_excel)

# Multi-county project check — moved to input stage
multi_county_check = df[
    (df["County"].astype(str).str.strip().str.lower() == "multi-county projects") &
    (
        df["Project Name Update for Multi"].isnull()
        # | ~df["Project Name Update for Multi"].str.contains(r"\(\s*[^()]*\s*\)", na=False)
    )
].copy()

if not multi_county_check.empty:
    multi_county_check.insert(0, 'timestamp', timestamp_str)
    multi_county_check.to_csv(f"empty_project_multi_county_qc_check_{timestamp_str}.csv", index=False)

# Normalize casing
df["From"] = df["From"].astype(str).str.title()
df["To"] = df["To"].astype(str).str.title()

# Format monetary columns early
df['Construction Cost Estimate'] = df['Construction Cost Estimate'].apply(lambda x: f"${int(x):,}" if pd.notnull(x) else '')
for i in range(1, 8):
    col = f'Funding line {i}'
    if col in df.columns:
        df[col] = df[col].apply(lambda x: f"${int(x):,}" if pd.notnull(x) else '')
df['Sum Total'] = df['Sum Total'].apply(lambda x: f"${int(x):,}" if pd.notnull(x) else '')

# Load text replacement rules
rules = pd.read_csv(rules_csv)

def apply_text_replacements(text, column_name=None, row_data=None):
    if not isinstance(text, str):
        return text
    original_text = text
    for _, rule in rules.iterrows():
        pattern = str(rule['Issue Regex']) if pd.notnull(rule['Issue Regex']) else ''
        replacement = str(rule['Resolution Regex']) if pd.notnull(rule['Resolution Regex']) else ''
        try:
            updated_text = re.sub(pattern, replacement, text)
        except Exception as e:
            # print(f"Regex error: pattern={pattern}, replacement={replacement}, text={text}") #################### Print Statement
            continue  # Skip invalid pattern/replacement

        if updated_text != text:
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            district = row_data['DISTRICT'] if 'DISTRICT' in row_data else ''
            ccsj = row_data['CCSJ'] if 'CCSJ' in row_data else ''
            csj = row_data['Project ID (CSJ Number)'] if 'Project ID (CSJ Number)' in row_data else ''
            with open(log_file, 'a', encoding='utf-8') as f:
                f.write(f'"{timestamp}","{district}","{ccsj}","{csj}","{column_name}","{text}","{updated_text}"\n')
            text = updated_text
    return text

for col in ['From', 'To']:
    if col in df.columns:
        df[col] = df.apply(lambda row: apply_text_replacements(row[col], col, row), axis=1)

prepositions = {"In", "On", "At", "To", "From", "Of", "With", "By", "Into", "Onto", "Over", "Under", "Across", "Through"}

def fix_prepositions(text):
    if not isinstance(text, str):
        return text
    words = text.split()
    new_words = []
    for i, word in enumerate(words):
        # Capitalize only if it's the first word and a known preposition
        if i == 0 and word.capitalize() in prepositions:
            new_words.append(word.capitalize())
        elif word.capitalize() in prepositions:
            new_words.append(word.lower())
        else:
            new_words.append(word)
    return " ".join(new_words)

# Apply to 'From' and 'To'
df["From"] = df["From"].apply(fix_prepositions)
df["To"] = df["To"].apply(fix_prepositions)

def fix_bu_bi(text, highway):
    if not isinstance(text, str) or not isinstance(highway, str):
        return text
    # For US highways
    if re.search(r'\b[Uu][Ss]\s?(\d+)\b', highway):
        return re.sub(r'\b[Bb][Uu]\s?(\d+[a-zA-Z]?)\b', r'BUS \1', text)
    # For IH highways
    elif re.search(r'\b[Ii][Hh]\s?(\d+)\b', highway):
        return re.sub(r'\b[Bb][Uu]\s?(\d+[a-zA-Z]?)\b', r'BI-\1', text)
    return text

# Apply using row-wise logic since we need both columns
df["From"] = df.apply(lambda row: fix_bu_bi(row["From"], row["Highway"]), axis=1)
df["To"]   = df.apply(lambda row: fix_bu_bi(row["To"], row["Highway"]), axis=1)

# Merge Categories and Funding Lines
for i in range(1, 8):
    cat_col = f'Category {i} Name'
    fund_col = f'Funding line {i}'
    df[f'Merged Category {i}'] = df[cat_col].fillna('').astype(str) + ' - ' + df[fund_col].fillna('').astype(str)

df['All Merged Categories'] = df[[f'Merged Category {i}' for i in range(1, 8)]].apply(lambda x: '\n'.join(filter(None, x)), axis=1)
# Only re-format if it's not already a string with a $ sign
df['Sum Total'] = df['Sum Total'].apply(lambda x: f"${int(float(str(x).replace('$','').replace(',',''))):,}" if pd.notnull(x) else '')
df['PROJECT NAME/ PROJECT ID (CSJ NUMBER)'] = df[['Project Name', 'Project Name Update for Multi', 'Project ID (CSJ Number)']].apply(lambda x: ' '.join(x.dropna().astype(str)), axis=1)
df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'] = df[['All Merged Categories', 'TOTAL', 'Sum Total', 'Comments']].apply(lambda x: ' '.join(x.fillna('').astype(str)), axis=1)

# Parse Construction Cost Estimate and Sum Total into float
def parse_dollar_clean(s):
    try:
        return float(str(s).replace("$", "").replace(",", "").strip())
    except:
        return None

df["Parsed Const Cost"] = df["Construction Cost Estimate"].apply(parse_dollar_clean)
df["Parsed Sum Total"] = df["Sum Total"].apply(parse_dollar_clean)
df["Cost Diff"] = (df["Parsed Const Cost"] - df["Parsed Sum Total"]).abs()

# Columns to drop from the output
cols_to_exclude = [
    'Merged Category 1', 'Merged Category 2', 'Merged Category 3',
    'Merged Category 4', 'Merged Category 5', 'Merged Category 6',
    'Merged Category 7', 'All Merged Categories',
    'PROJECT NAME/ PROJECT ID (CSJ NUMBER)',
    'AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY',
    'Parsed Const Cost', 'Parsed Sum Total'
]

# Keep only mismatches over $1
cost_qc_check = df[df["Cost Diff"] > 1].copy()

if not cost_qc_check.empty:
    cost_qc_check.insert(0, 'timestamp', timestamp_str)
    cost_qc_check.drop(columns=[col for col in cols_to_exclude if col in cost_qc_check.columns], inplace=True)
    cost_qc_check.to_csv(f"one_dollar_qc_check_{timestamp_str}.csv", index=False)

# Sort MAP ID
def map_id_sort_key(map_id):
    if pd.isnull(map_id):
        return (np.inf, '')  # Place nulls last
    match = re.match(r'(\d+)([a-zA-Z]*)', str(map_id).strip())
    if match:
        num = int(match.group(1))
        suffix = match.group(2).lower()
        return (num, suffix)
    return (np.inf, '')  # Non-matching strings go last

# Apply sort key and sort by DISTRICT → Map ID → CSJ
if "Map ID" in df.columns and "DISTRICT" in df.columns and "Project ID (CSJ Number)" in df.columns:
    df["__map_sort_key__"] = df["Map ID"].apply(map_id_sort_key)
    df.sort_values(by=["DISTRICT", "__map_sort_key__", "Project ID (CSJ Number)"], inplace=True)
    df.drop(columns="__map_sort_key__", inplace=True)


# Cleanup
columns_to_drop = [
    'Highway Sort ID', 'CCSJ', 'Breakline',
    *[f'Category {i} Name' for i in range(1, 8)],
    *[f'Funding line {i}' for i in range(1, 8)],
    *[f'Merged Category {i}' for i in range(1, 8)],
    'Project Name', 'Project Name Update for Multi', 'Project ID (CSJ Number)',
    'All Merged Categories', 'TOTAL', 'Comments'
]
df.drop(columns=[col for col in columns_to_drop if col in df.columns], inplace=True)

column_renames = {
    'Map ID': 'MAP ID', 'DISTRICT': 'DISTRICT', 'County': 'COUNTY', 'Highway': 'HIGHWAY',
    'From': 'FROM', 'To': 'TO', 'Est Let Date Range': 'EST LET DATE RANGE',
    'Construction Cost Estimate': 'CONSTRUCTION COST ESTIMATE', 'UTP Action': 'UTP ACTION',
    'Toll': 'TOLL', 'PROJECT NAME/ PROJECT ID (CSJ NUMBER)': 'PROJECT NAME/ PROJECT ID (CSJ NUMBER)',
    'AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY': 'AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY', 'Tier': 'TIER'
}
df.rename(columns=column_renames, inplace=True)

final_columns = [
    'MAP ID', 'DISTRICT', 'COUNTY', 'HIGHWAY', 'PROJECT NAME/ PROJECT ID (CSJ NUMBER)',
    'FROM', 'TO', 'EST LET DATE RANGE', 'CONSTRUCTION COST ESTIMATE', 'UTP ACTION',
    'TOLL', 'AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY', 'TIER'
]
df = df[[col for col in final_columns if col in df.columns]]

# Final formatting
df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'] = df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'].replace('-', '', regex=True)
df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'] = df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'].str.replace(r'\s+', ' ', regex=True).str.strip()
df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'] = df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'].str.replace("Remaining funding TBD", "\nRemaining funding TBD")
df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'] = df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'].str.replace("TOTAL", "\nTOTAL")
df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'] = df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'].str.replace(r'(?<!^)Cat\.', r'\nCat.', regex=True)

def remove_decimal_total(text):
    lines = text.splitlines()
    new_lines = []
    for line in lines:
        if line.startswith("TOTAL"):
            try:
                parts = line.split(" ")
                parts[-1] = f"${int(float(parts[-1].replace(',', '').replace('$', ''))):,}"
                new_lines.append(" ".join(parts))
            except:
                new_lines.append(line)
        else:
            new_lines.append(line)
    return "\n".join(new_lines)

df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'] = df['AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY'].apply(remove_decimal_total)

# Highway = Various → Map ID = N/A
df.loc[df["HIGHWAY"].str.strip().str.lower() == "various", "MAP ID"] = "N/A"

# Output
with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
    for district, group in df.groupby('DISTRICT'):
        rows = []
        current_county = None
        for _, row in group.iterrows():
            if row['COUNTY'] != current_county:
                rows.append([row['COUNTY']] + [''] * (len(group.columns) - 1))
                current_county = row['COUNTY']
            rows.append(row.tolist())
        district_df = pd.DataFrame(rows, columns=group.columns)
        district_df.to_excel(writer, sheet_name=district[:31], index=False)

wb = load_workbook(output_excel)
county_fill = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
font_bold_white = Font(bold=True, color="FFFFFF")
county_font = Font(bold=True)
center_alignment = Alignment(horizontal="center", vertical="center")
green_fill = PatternFill(start_color="66CC66", end_color="66CC66", fill_type="solid")

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    for cell in ws[1]:
        cell.font = font_bold_white
        cell.fill = header_fill
    for col in ws.columns:
        max_length = max(len(str(cell.value)) for cell in col if cell.value) + 2
        ws.column_dimensions[get_column_letter(col[0].column)].width = max_length
    # Enable wrapping in "AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY"
    wrap_alignment = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            if cell.column == list(ws.iter_cols())[final_columns.index("AUTHORIZED CONSTRUCTION FUNDING BY CATEGORY")][0].column:
                cell.alignment = wrap_alignment
    for row in range(2, ws.max_row + 1):
        first_cell = ws[f"A{row}"]
        if first_cell.value and all(ws[f"{get_column_letter(col)}{row}"].value == "" for col in range(2, len(ws[1]) + 1)):
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(ws[1]))
            first_cell.fill = county_fill
            first_cell.font = county_font
            first_cell.alignment = center_alignment
        if first_cell.value and ("County" in first_cell.value or "Multi-County Projects" in first_cell.value):
            ws.merge_cells(f"A{row}:M{row}")
            ws[f"A{row}"].alignment = Alignment(horizontal="left", vertical="center")
            ws[f"A{row}"].fill = green_fill

wb.save(output_excel)
