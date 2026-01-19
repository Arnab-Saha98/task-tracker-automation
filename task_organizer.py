import pandas as pd

# 1. Setup - Update the filename if it chages
file_name = 'Electrification Task Tracker - Internal.xlsx'
sheet_name = 'Tasks List'

try:
    # Load the data
    print(f"Reading {file_name}...")
    df = pd.read_excel(file_name, sheet_name=sheet_name)

    # Filter out Closed Status (Column K / 'Status2')
    # Using .str.strip().str.title() to catch "closed ", "Closed", or "CLOSED"
    df = df[df['Status2'].astype(str).str.strip().str.title() != 'Closed']

    # Clean and extract
    # Drop rows where 'Owner Lead' is empty to get a clean list
    df_clean = df.dropna(subset=['Owner Lead'])

    # Modify with enahanced split logic to handle '/', ',', and '&' and replace common separators with a unified '/'
    # Advanced Split: If 'Owner Lead' is "Ziad/Martin",
    # we turn it into two separate rows so both get responsibility
    df['Owner Lead'] = (df['Owner Lead'].astype(str)
                        .str.replace(' / ', '/')
                        .str.replace(', ', '/')
                        .str.replace('&','/')
                        .str.replace(' /', '/')
                        .str.replace('/ ', '/'))
    
    # Explode the list so "Ziad/Martin" becomes two rows
    df = df.assign(Owner=df['Owner Lead'].str.split('/')).explode('Owner')

    # Clean up names and strip extra spaces and standardize casing
    df['Owner'] = df['Owner'].str.strip().str.title()

    # 4. Group by Person
    # Creating a list of Issue Numbers for every unique name in Column G
    #summary = df_clean.groupby('Owner Lead')['Issue #'].apply(lambda x: list(x)).reset_index()
    summary = df.groupby('Owner')['Issue #'].apply(lambda x: sorted(list(set(x)))).reset_index()

    # Format and Display for terminal
    print("\n" + "="*40)
    print("    ACTIVE WORKLOAD BY PERSON")
    print(" (Excluding 'Closed' items)")
    print("="*40)

    #for index, row in summary.iterrows():
    #    person = row['Owner Lead']
    #    issues = ", ".join(map(str, row['Issue #']))
    #    print(f"Person {person.upper()}")
    #    print(f"  Items: {issues}\n")

    # print("\n--- INDIVIDUAL WORKLOAD SUMMARY ---")
    for _, row in summary.iterrows():
        name = row['Owner']
        issues = ", ".join(map(str, row['Issue #']))
        count = len(row['Issue #'])
        print(f"{name} ({count} active items)")
        print(f"      Tasks: {issues}\n")

    # 6. Export to Excel
    summary.columns = ['Team Member', 'Active Issue Numbers']
    summary.to_excel('Active_Task_Summary.xlsx', index=False)
    print(f" Success! A Summary has been saved to 'Active_Task_Summary.xlsx'")

except FileNotFoundError:
    print(" Error: The Excel file was not found. Make sure it is in the same folder as this script.")
except Exception as e:
    print(f" An error occured: {e}")
