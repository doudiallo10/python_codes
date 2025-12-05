import pandas as pd
import re
from tkinter import Tk
from tkinter.filedialog import askopenfilename
from snowflake.snowpark import Session
from rapidfuzz import process
import warnings


def create_session():
    connection_parameters = {
        "account": "ACCOUNT",
        "user": "USER",
        "password": "PASSWORD",
        "role": "ROLE",
        "warehouse": "WAREHOUSE",
        "database": "DATABASE",
        "schema": "SCHEMA"
    }
    return Session.builder.configs(connection_parameters).create()

def get_item_mfg_table(session):
    return session.table("item_mfg_table_goes_here").to_pandas()

def get_ps_mfg_table(session):
    return session.table("mfg_table_goes_here").to_pandas()

# Suppress UserWarning from openpyxl
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
#Suppress Depreciation Warning message
warnings.filterwarnings("ignore", category=DeprecationWarning)

Tk().withdraw()  # Hide the root Tkinter window;
file_path = askopenfilename(
    title="Select the ServiceNow Extract file",
    filetypes=[("Excel files", "*.xlsx *.xls")]
)

if not file_path:
    print("No file selected. Exiting.")
    exit()

# Load the file
path=r"Enter path here"

#Create snoflake session
session = create_session()


#snowflake pull
item_mfg_table=get_item_mfg_table(session)
item_mfg_table = item_mfg_table.rename(columns={
    "INV_ITEM_ID": "Item ID",
    "MFG_ID": "New Manufacturer",
    "MFG_ITM_ID": "New MFG Part Number"
})
ps_mfg_table=get_ps_mfg_table(session)

# Clean data from servicenow export
def extract_fields(row):
    text = str(row.get('Additional comments', ''))

    item_id= re.search(r'change for item\s([A-za-z0-9]+)', text, re.IGNORECASE)
    new_mfg = re.search(r'New Manufacturer\s+(.*?)(?:\n|$)', text, re.IGNORECASE)
    new_part = re.search(r'New MFG Part Number\s+(.*)', text, re.IGNORECASE)
    new_desc = re.search(r'New Description\s+(.*?)(?:\n|$)', text, re.DOTALL)
    time_created=re.match(r'^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})', text) #added this to extract/format date

    new_mfg_val=new_mfg.group(1).strip() if new_mfg else None

    #Added this to mark as null if the value returned is in the below
    if new_mfg_val and new_mfg_val.lower().startswith((
            "the information in this communication",
            "old mfg part number",
            "new mfg part number",
            "old description",
            "new description",
            "old manufacturer",
            "new manufacturer"
    )):
        new_mfg_val=None

    extracted_date=pd.to_datetime(time_created.group(1)) if time_created else None




    return pd.Series({
        'Item ID': item_id.group(1).strip() if item_id else None,
        'New Manufacturer':new_mfg_val,
        'New MFG Part Number': new_part.group(1).strip() if new_part else None,
        'New Description': new_desc.group(1).strip() if new_desc else None,
        'Request Date':extracted_date
    })

df = pd.read_excel(file_path)

if 'Short description' not in df.columns:
    print("Column 'Short Description' not found in your Excel file. Exiting.")
    exit()

df = df[df['Short description'].str.contains('SDI', case=False, na=False)]


if 'Additional comments' not in df.columns:
    print("Column 'Additional comments' not found in your Excel file.")
else:

    extracted = df.apply(extract_fields, axis=1)

    df = pd.concat([df, extracted], axis=1)

#Converting this to datetime to avoid future formatting issues
df['Request Date']=pd.to_datetime(df['Request Date'], errors='coerce')

df_mfg=df[['Item ID', 'New Manufacturer', 'New MFG Part Number', 'Request Date']].copy()
#Added this line to only include MFG/MFGPN with actual data
df_mfg=df_mfg[df_mfg['New Manufacturer'].notna() | df_mfg['New MFG Part Number'].notna()]

def fill_from_duplicates(item_id, group):
    group = group.sort_values(by='Request Date', ascending=False).reset_index(drop=True)
    latest = group.iloc[0].copy()

#The items are grouped by item id if duplicates are found and sorted by the extracted_date value. The latest value is
#picked based on whether the value for the latest MFG, MFGPN is null.

    for col in ['New Manufacturer', 'New MFG Part Number']:
        if not latest[col] or pd.isna(latest[col]) or str(latest[col]).strip() == '':
            for _, row in group.iloc[1:].iterrows():
                val = row[col]
                if pd.notna(val) and str(val).strip():
                    latest[col] = val
                    break

    latest['Item ID'] = item_id
    return latest

#This may need to be revisited, it outputs a depreciation warning, may need to revisit later. Error message suppressed
df_mfg = (
    df_mfg.groupby('Item ID', group_keys=False)
    .apply(lambda group: fill_from_duplicates(group['Item ID'].iloc[0], group.drop(columns=['Item ID'])))
    .reset_index(drop=True)
)

#Snowlake merge to existing data in the catalog
merged=df_mfg.merge(
    item_mfg_table[['Item ID', 'New Manufacturer','New MFG Part Number']],
    on="Item ID",
    how='left',
    suffixes=('', '_snowflake'))

print("Merged columns:", merged.columns.tolist())

for col in ['New Manufacturer', 'New MFG Part Number']:
    snowflake_col = f"{col}_snowflake"
    if snowflake_col in merged.columns:
        merged[col] = merged[col].fillna(merged[snowflake_col])
        merged.drop(columns=[snowflake_col], inplace=True)
    else:
        print(f"Warning: Expected column '{snowflake_col}' not found in merged DataFrame.")

df['SDIXEOL']='SDIXEOL'
merged['SDIXEOL']='SDIXEOL'

# Clean description rows with no info available
desc_filtered = df[df['New Description'].notna() & (df['New Description'].str.strip() != '')]


item_mfg_names = [name.upper() for name in ps_mfg_table['MFG_ID'].dropna().astype(str).unique().tolist()]

def get_top_matches(value):
    if pd.isna(value) or not str(value).strip():
            return [None] * 5

    value_upper=str(value).upper().strip()
    if value_upper in item_mfg_names:
        return [None] * 5

    matches = process.extract(value, item_mfg_names, limit=5)
    return [match[0] for match in matches]


match_columns = ['Closest Match 1', 'Closest Match 2', 'Closest Match 3', 'Closest Match 4', 'Closest Match 5']
merged[match_columns] = merged['New Manufacturer'].apply(get_top_matches).apply(pd.Series)

desc_filtered[['Item ID', 'New Description', 'SDIXEOL']].to_csv(
    fr"{path}\description.csv",
        index=False,
        sep="^",
        header=False,
        quoting=3, #used to be csv.QUOTE_NONE
        escapechar= "\\",
    )

merged['New Manufacturer'] = merged['New Manufacturer'].str.upper()

cols_to_export = ['Item ID', 'New Manufacturer'] + match_columns + ['New MFG Part Number', 'SDIXEOL']
merged[cols_to_export].to_csv(fr"{path}\mfg_mfgpn.csv", index=False, sep="^", header=False)

print("Files saved successfully.")
