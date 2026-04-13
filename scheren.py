import pandas as pd
from pathlib import Path

REQUIRED_COLS = ['Schlüssel', 'Kennzeichen', '#Pal']

def _group_dataframe_by_schluessel(df: pd.DataFrame) -> pd.DataFrame:
    # Keep only needed columns
    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}. Expected {REQUIRED_COLS}.")

    df = df[REQUIRED_COLS].copy()

    # Parse and clean
    df['Schlüssel'] = pd.to_datetime(df['Schlüssel'], dayfirst=True, errors='coerce')
    df['#Pal'] = pd.to_numeric(df['#Pal'], errors='coerce')
    df['Kennzeichen'] = df['Kennzeichen'].astype(str).str.strip()

    # Drop rows with invalid key or pallets
    df = df.dropna(subset=['Schlüssel', '#Pal', 'Kennzeichen'])

    # Group by exact timestamp and Kennzeichen, sum pallets
    grouped = (
        df.groupby(['Schlüssel', 'Kennzeichen'], as_index=False)['#Pal']
          .sum()
          .sort_values(['Schlüssel', 'Kennzeichen'])
    )

    # Format Schlüssel (keep date and time)
    grouped['Schlüssel'] = pd.to_datetime(grouped['Schlüssel']).dt.strftime('%d.%m.%Y %H:%M')

    return grouped


def group_workbook_by_schluessel(input_path, output_path, sheet_names=None):
    """
    Read all sheets from an Excel workbook, group by exact 'Schlüssel' timestamp and 'Kennzeichen',
    sum '#Pal', and write results sheet-wise into a new Excel workbook.

    - input_path: path to .xlsx/.xls
    - output_path: path to the result .xlsx/.xls
    - sheet_names: optional list of sheet names to process; if None, process all sheets
    """
    in_path = Path(input_path)
    if not in_path.exists():
        raise FileNotFoundError(f"Input file not found: {in_path}")
    if not str(in_path).lower().endswith(('.xlsx', '.xls')):
        raise ValueError("This function expects an Excel file with multiple sheets (.xlsx/.xls).")

    # Read all sheets
    xfile = pd.ExcelFile(in_path)
    to_process = sheet_names if sheet_names is not None else xfile.sheet_names

    results = {}
    for sh in to_process:
        df = pd.read_excel(in_path, sheet_name=sh)
        try:
            grouped = _group_dataframe_by_schluessel(df)
        except ValueError as e:
            # If required columns missing, create an empty result with headers
            grouped = pd.DataFrame(columns=REQUIRED_COLS)
        results[sh] = grouped

    # Write all grouped results to a new workbook (sheet-wise)
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        for sh, gdf in results.items():
            # Excel sheet names have a 31-character limit; truncate if necessary
            safe_name = sh[:31]
            gdf.to_excel(writer, index=False, sheet_name=safe_name)

    return results


# Example usage:
results = group_workbook_by_schluessel('WE_Scheren.xlsx', 'WE_Scheren_Grouped_Output.xlsx')
for sheet, df in results.items():
    print(f"Sheet: {sheet}")
    print(df.head())