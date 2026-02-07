
import pandas as pd
import os

# Define path
base_dir = r"c:\College\Notes\SDTT\SOFTWARE\1142\Automatic-Time-Table-Final_2.0"
input_path = os.path.join(base_dir, "sdtt_inputs", "course_data.xlsx")

print(f"Reading {input_path}...")

try:
    df = pd.read_excel(input_path)
    print("Columns:", df.columns.tolist())
    
    # Filter for EC161
    # Check if 'Course Code' exists
    if 'Course Code' in df.columns:
        # Normalize column names for easier access if needed, but try direct access first
        
        # Look for EC161
        mask = df['Course Code'].astype(str).str.contains('EC161', case=False, na=False)
        ec161_rows = df[mask]
        
        if not ec161_rows.empty:
            print(f"\nFound {len(ec161_rows)} rows for EC161:")
            # Columns of interest
            with open('ec161_debug_output.txt', 'w') as f:
                f.write(f"{'Dept':<10} {'Code':<10} {'Combined':<10} {'LTPSC':<10}\n")
                f.write("-" * 40 + "\n")
                for idx, row in ec161_rows.iterrows():
                    dept = str(row.get('Department', 'N/A'))
                    code = str(row.get('Course Code', 'N/A'))
                    combined = str(row.get('COMBINED CLASS ', 'N/A'))
                    ltpsc = str(row.get('LTPSC', 'N/A'))
                    f.write(f"{dept:<10} {code:<10} {combined:<10} {ltpsc:<10}\n")
            print("Output written to ec161_debug_output.txt")
        else:
            print("EC161 not found in Course Code column.")
    else:
        print("Course Code column not found.")

except Exception as e:
    print(f"Error reading file: {e}")
