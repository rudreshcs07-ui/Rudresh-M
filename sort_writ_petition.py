import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter

# Define the custom sort order for offices (EXACT ORDER AS PROVIDED)
office_sort_order = [
    "DC OFFICE DHARWAD",
    "AC OFFICE DHARWAD",
    "TALUK OFFICE ALNAVAR",
    "TALUK OFFICE ANNIGERI",
    "TALUK OFFICE DHARWAD",
    "TALUK OFFICE HUBLI",
    "TALUK OFFICE HUBLI NAGAR",
    "TALUK OFFICE KALGATAGI",
    "TALUK OFFICE KUNDGOL",
    "TALUK OFFICE NAVALGUND",
    "DDLR OFFICE DHARWAD",
    "ADLR City Survey office Dharwad",
    "ADLR CITY SURVEY OFFICE HUBLI",
    "ADLR OFFICE ANNIGERI",
    "ADLR OFFICE DHARWAD",
    "ADLR OFFICE HUBLI",
    "ADLR OFFICE HUBLI NAGAR",
    "ADLR OFFICE KUNDGOL",
    "ADLR OFFICE NAVALGUND"
]

def sort_writ_petition_data(input_file, output_file=None):
    """
    Sort Writ Petition data by custom office order
    """
    if output_file is None:
        output_file = input_file.replace('.xlsx', '_Sorted.xlsx').replace('.xls', '_Sorted.xls')
    
    # Read the Excel file, skipping header rows
    df = pd.read_excel(input_file, sheet_name=0)
    
    # Get the department column name (first column typically contains department names)
    dept_column = df.columns[0]
    
    # Remove 'Grand Total' row temporarily
    grand_total_row = None
    if 'Grand Total' in df[dept_column].values:
        grand_total_idx = df[df[dept_column] == 'Grand Total'].index[0]
        grand_total_row = df.loc[grand_total_idx].copy()
        df = df[df[dept_column] != 'Grand Total']
    
    # Create a mapping for custom order
    sort_order_map = {office: idx for idx, office in enumerate(office_sort_order)}
    
    # Add a temporary column with sort indices
    df['_sort_index'] = df[dept_column].map(sort_order_map)
    
    # Sort by the index (offices not in the list will have NaN and appear at the end)
    df = df.sort_values('_sort_index')
    
    # Remove the temporary sort column
    df = df.drop('_sort_index', axis=1)
    
    # Add Grand Total row back at the end if it existed
    if grand_total_row is not None:
        df = pd.concat([df, grand_total_row.to_frame().T], ignore_index=True)
    
    # Save to Excel with formatting preserved as much as possible
    df.to_excel(output_file, sheet_name='Writ Petition', index=False)
    
    print(f"✓ Sorted file saved to: {output_file}")
    print(f"✓ Total department entries sorted: {len(df) - (1 if grand_total_row is not None else 0)}")
    print(f"\nSort Order Applied:")
    for idx, office in enumerate(office_sort_order, 1):
        print(f"  {idx}. {office}")

if __name__ == "__main__":
    # Update the filename as needed
    input_file = "Writ Petition.xlsx"  # Change to your actual file name
    sort_writ_petition_data(input_file)
