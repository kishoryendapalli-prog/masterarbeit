# import pandas as pd
# from pathlib import Path

# REQUIRED_COLS = ['Schlüssel', 'Kennzeichen', '#Pal']

# def _group_dataframe_by_schluessel(df: pd.DataFrame) -> pd.DataFrame:
#     # Validate required columns
#     missing = [c for c in REQUIRED_COLS if c not in df.columns]
#     if missing:
#         # Return empty dataframe with expected columns if sheet doesn't match schema
#         return pd.DataFrame(columns=REQUIRED_COLS)

#     df = df[REQUIRED_COLS].copy()

#     # Parse and clean
#     df['Schlüssel'] = pd.to_datetime(df['Schlüssel'], dayfirst=True, errors='coerce')
#     df['#Pal'] = pd.to_numeric(df['#Pal'], errors='coerce')
#     df['Kennzeichen'] = df['Kennzeichen'].astype(str).str.strip()

#     # Drop rows with invalid key or pallets
#     df = df.dropna(subset=['Schlüssel', '#Pal', 'Kennzeichen'])

#     # Group by exact timestamp and Kennzeichen, sum pallets
#     grouped = (
#         df.groupby(['Schlüssel', 'Kennzeichen'], as_index=False)['#Pal']
#           .sum()
#           .sort_values(['Schlüssel', 'Kennzeichen'])
#     )

#     return grouped


# def workbook_to_single_all_months(
#     input_path: str,
#     output_path: str,
#     top_n: int = 10
# ):
#     """
#     Read all sheets in an Excel file, group by exact 'Schlüssel' timestamp and 'Kennzeichen',
#     sum '#Pal', and write a single output file with one sheet 'All_Months' containing:
#       - Combined grouped data (Schlüssel, Kennzeichen, #Pal)
#       - Analytics appended below (overall totals, totals by Kennzeichen, by month, by day)
#     """
#     in_path = Path(input_path)
#     if not in_path.exists():
#         raise FileNotFoundError(f"Input file not found: {in_path}")
#     if not str(in_path).lower().endswith(('.xlsx', '.xls')):
#         raise ValueError("Input must be an Excel file (.xlsx/.xls).")

#     # Read all sheets and group individually
#     xfile = pd.ExcelFile(in_path)
#     grouped_sheets = []
#     for sh in xfile.sheet_names:
#         df = pd.read_excel(in_path, sheet_name=sh)
#         g = _group_dataframe_by_schluessel(df)
#         if not g.empty:
#             grouped_sheets.append(g)

#     # Combine all grouped data across sheets
#     all_months_df = (
#         pd.concat(grouped_sheets, ignore_index=True)
#         if grouped_sheets else pd.DataFrame(columns=REQUIRED_COLS)
#     )

#     # Prepare analytics
#     summary_df = pd.DataFrame(columns=['Metric', 'Value'])
#     top_by_kennzeichen = pd.DataFrame(columns=['Kennzeichen', '#Pal'])
#     totals_by_month = pd.DataFrame(columns=['Month', '#Pal'])
#     totals_by_day = pd.DataFrame(columns=['Date', '#Pal'])

#     if not all_months_df.empty:
#         # Derived date fields for analytics
#         all_months_df['Date'] = all_months_df['Schlüssel'].dt.floor('D')
#         all_months_df['Month'] = all_months_df['Schlüssel'].dt.to_period('M').astype(str)

#         # Overall totals
#         total_pallets = int(all_months_df['#Pal'].sum())
#         total_rows = int(len(all_months_df))
#         unique_days = int(all_months_df['Date'].nunique())
#         avg_per_day = float(all_months_df.groupby('Date')['#Pal'].sum().mean()) if unique_days > 0 else 0.0
#         max_day_pallets = int(all_months_df.groupby('Date')['#Pal'].sum().max()) if unique_days > 0 else 0

#         summary_df = pd.DataFrame({
#             'Metric': [
#                 'Overall Total Pallets',
#                 'Total Grouped Events (rows)',
#                 'Unique Days',
#                 'Average Pallets per Day',
#                 'Max Pallets in a Day',
#             ],
#             'Value': [
#                 total_pallets,
#                 total_rows,
#                 unique_days,
#                 round(avg_per_day, 2),
#                 max_day_pallets,
#             ]
#         })

#         # Totals by Kennzeichen (Top N)
#         top_by_kennzeichen = (
#             all_months_df.groupby('Kennzeichen', as_index=False)['#Pal']
#             .sum()
#             .sort_values('#Pal', ascending=False)
#             .head(top_n)
#         )

#         # Totals by Month
#         totals_by_month = (
#             all_months_df.groupby('Month', as_index=False)['#Pal']
#             .sum()
#             .sort_values('Month')
#         )

#         # Totals by Day
#         totals_by_day = (
#             all_months_df.groupby('Date', as_index=False)['#Pal']
#             .sum()
#             .sort_values('Date')
#         )
#         totals_by_day['Date'] = totals_by_day['Date'].dt.strftime('%d.%m.%Y')

#     # Write single-sheet output
#     with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
#         sheet_name = 'All_Months'
#         # Combined data first (format Schlüssel with date+time)
#         all_out = all_months_df[['Schlüssel', 'Kennzeichen', '#Pal']].copy()
#         if not all_out.empty:
#             all_out['Schlüssel'] = all_out['Schlüssel'].dt.strftime('%d.%m.%Y %H:%M')
#         all_out.to_excel(writer, index=False, sheet_name=sheet_name, startrow=0)

#         # Append analytics below combined data
#         start_row = len(all_out) + 2  # blank row
#         if not summary_df.empty:
#             summary_df.to_excel(writer, index=False, sheet_name=sheet_name, startrow=start_row)
#             start_row += len(summary_df) + 2

#         if not top_by_kennzeichen.empty:
#             top_by_kennzeichen.to_excel(writer, index=False, sheet_name=sheet_name, startrow=start_row)
#             start_row += len(top_by_kennzeichen) + 2

#         if not totals_by_month.empty:
#             totals_by_month.to_excel(writer, index=False, sheet_name=sheet_name, startrow=start_row)
#             start_row += len(totals_by_month) + 2

#         if not totals_by_day.empty:
#             totals_by_day.to_excel(writer, index=False, sheet_name=sheet_name, startrow=start_row)

#     return all_months_df


# # Example usage:
# combined_df = workbook_to_single_all_months(
#     'WE_Scheren.xlsx',
#     'WE_Scheren_All_Months_Analytics.xlsx',
#     top_n=10
# )
# print(f"Combined rows: {len(combined_df)}")



import os
import re
import numpy as np
import pandas as pd
from pathlib import Path

REQUIRED_COLS = ['Schlüssel', 'Kennzeichen', '#Pal']

def _extract_ddmmyyyy(s):
    m = re.search(r'\b(\d{2}\.\d{2}\.\d{4})\b', str(s))
    return m.group(1) if m else None

def _extract_time(s):
    m = re.search(r'\b(\d{2}:\d{2}(?::\d{2})?)\b', str(s))
    return m.group(1) if m else None

def _group_dataframe_by_schluessel(df: pd.DataFrame) -> pd.DataFrame:
    # Validate required columns
    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        # Return empty dataframe with expected columns if sheet doesn't match schema
        return pd.DataFrame(columns=REQUIRED_COLS)

    # Keep Datum if available (used to recover date for time-only Schlüssel)
    keep_cols = REQUIRED_COLS + (['Datum'] if 'Datum' in df.columns else [])
    df = df[keep_cols].copy()

    # Clean
    df['#Pal'] = pd.to_numeric(df['#Pal'], errors='coerce')
    df['Kennzeichen'] = df['Kennzeichen'].astype(str).str.strip()

    # Parse Schlüssel and Datum to datetime (may produce NaT for malformed/time-only)
    sch_dt = pd.to_datetime(df['Schlüssel'], dayfirst=True, errors='coerce')
    if 'Datum' in df.columns:
        dat_dt = pd.to_datetime(df['Datum'], dayfirst=True, errors='coerce').ffill().bfill()
    else:
        dat_dt = None

    # Build a robust string label for exact timestamp grouping:
    # 1) use parsed Schlüssel formatted as dd.mm.yyyy HH:MM
    label = pd.Series(index=df.index, dtype='object')
    label_parsed = sch_dt.dt.strftime('%d.%m.%Y %H:%M')

    # 2) fallback: extract dd.mm.yyyy and time tokens from Schlüssel (handles 00.01.1900, 23:26:30, etc.)
    sch_date_tok = df['Schlüssel'].apply(_extract_ddmmyyyy)
    sch_time_tok = df['Schlüssel'].apply(_extract_time)
    sch_fallback = np.where(
        sch_date_tok.notna() & sch_time_tok.notna(),
        sch_date_tok + ' ' + sch_time_tok,
        sch_date_tok
    )

    # 3) fallback: use Datum (parsed or token) + time from Schlüssel (if any)
    if dat_dt is not None:
        datum_fmt = dat_dt.dt.strftime('%d.%m.%Y')
        datum_tok = df['Datum'].apply(_extract_ddmmyyyy)
        # take whichever date representation is available
        datum_fallback_date = pd.Series(np.where(
            datum_fmt.notna(), datum_fmt, datum_tok
        ), index=df.index)
        datum_fallback = np.where(
            datum_fallback_date.notna() & sch_time_tok.notna(),
            datum_fallback_date + ' ' + sch_time_tok,
            datum_fallback_date
        )
    else:
        datum_fallback = pd.Series(index=df.index, dtype='object')

    # Compose label in priority order
    label = label_parsed
    label = pd.Series(np.where(label.notna(), label, sch_fallback), index=df.index)
    if 'Datum' in df.columns:
        label = pd.Series(np.where(label.notna(), label, datum_fallback), index=df.index)
    # final fallback: stable placeholder per row (avoid passing Index to fillna)
    label = label.fillna(pd.Series('Unparseable_', index=df.index) + df.index.astype(str))

    df['Schlüssel'] = label

    # Drop only rows where pallets or Kennzeichen are missing (never drop on Schlüssel)
    df = df.dropna(subset=['#Pal', 'Kennzeichen'])

    # Group by robust Schlüssel label (exact timestamp bucket) and Kennzeichen
    grouped = (
        df.groupby(['Schlüssel', 'Kennzeichen'], as_index=False)['#Pal']
          .sum()
          .sort_values(['Schlüssel', 'Kennzeichen'])
    )

    return grouped


def workbook_to_single_all_months(
    input_path: str,
    output_path: str,
    top_n: int = 10
):
    """
    Read all sheets in an Excel file, group by robust 'Schlüssel' label and 'Kennzeichen',
    sum '#Pal', and write a single output sheet 'All_Months' containing:
      - Combined grouped data (Schlüssel, Kennzeichen, #Pal)
      - Analytics appended below (overall totals, totals by Kennzeichen, by month, by day)
    """

    in_path = Path(input_path)
    if not in_path.exists():
        raise FileNotFoundError(f"Input file not found: {in_path}")
    if not str(in_path).lower().endswith(('.xlsx', '.xls')):
        raise ValueError("Input must be an Excel file (.xlsx/.xls).")

    # Read all sheets and group individually
    xfile = pd.ExcelFile(in_path)
    grouped_sheets = []
    for sh in xfile.sheet_names:
        df = pd.read_excel(in_path, sheet_name=sh)
        g = _group_dataframe_by_schluessel(df)
        if not g.empty:
            grouped_sheets.append(g)

    # Combine all grouped data across sheets
    all_months_df = (
        pd.concat(grouped_sheets, ignore_index=True)
        if grouped_sheets else pd.DataFrame(columns=REQUIRED_COLS)
    )

    # Prepare analytics
    summary_df = pd.DataFrame(columns=['Metric', 'Value'])
    top_by_kennzeichen = pd.DataFrame(columns=['Kennzeichen', '#Pal'])
    totals_by_month = pd.DataFrame(columns=['Month', '#Pal'])
    totals_by_day = pd.DataFrame(columns=['Date', '#Pal'])

    if not all_months_df.empty:
        # Derive Date and Month from robust Schlüssel label
        sch_parsed = pd.to_datetime(all_months_df['Schlüssel'], dayfirst=True, errors='coerce')
        sch_date_tok = all_months_df['Schlüssel'].apply(_extract_ddmmyyyy)

        # Date label: prefer parsed date; else extracted dd.mm.yyyy; else placeholder
        date_label = sch_parsed.dt.floor('D').dt.strftime('%d.%m.%Y')
        date_label = pd.Series(np.where(date_label.notna(), date_label, sch_date_tok), index=all_months_df.index)
        date_label = date_label.fillna(pd.Series('Unparseable_', index=all_months_df.index) + all_months_df.index.astype(str))
        all_months_df['Date'] = date_label

        # Month label: prefer parsed YYYY-MM; else derive from dd.mm.yyyy token; else 'Unparseable'
        month_parsed = sch_parsed.dt.to_period('M').astype(str)
        def ddmmyyyy_to_ym(s):
            if s and isinstance(s, str):
                dd, mm, yyyy = s.split('.')
                return f"{yyyy}-{mm}"
            return None
        month_tok = all_months_df['Schlüssel'].apply(lambda s: ddmmyyyy_to_ym(_extract_ddmmyyyy(s)))
        month_label = pd.Series(np.where(month_parsed.notna(), month_parsed, month_tok), index=all_months_df.index)
        month_label = month_label.fillna('Unparseable')
        all_months_df['Month'] = month_label

        # Overall totals
        total_pallets = int(all_months_df['#Pal'].sum())
        total_rows = int(len(all_months_df))
        unique_days = int(all_months_df['Date'].nunique())
        avg_per_day = float(all_months_df.groupby('Date')['#Pal'].sum().mean()) if unique_days > 0 else 0.0
        max_day_pallets = int(all_months_df.groupby('Date')['#Pal'].sum().max()) if unique_days > 0 else 0

        summary_df = pd.DataFrame({
            'Metric': [
                'Overall Total Pallets',
                'Total Grouped Events (rows)',
                'Unique Days',
                'Average Pallets per Day',
                'Max Pallets in a Day',
            ],
            'Value': [
                total_pallets,
                total_rows,
                unique_days,
                round(avg_per_day, 2),
                max_day_pallets,
            ]
        })

        # Totals by Kennzeichen (Top N)
        top_by_kennzeichen = (
            all_months_df.groupby('Kennzeichen', as_index=False)['#Pal']
            .sum()
            .sort_values('#Pal', ascending=False)
            .head(top_n)
        )

        # Totals by Month
        totals_by_month = (
            all_months_df.groupby('Month', as_index=False)['#Pal']
            .sum()
            .sort_values('Month')
        )

        # Totals by Day
        totals_by_day = (
            all_months_df.groupby('Date', as_index=False)['#Pal']
            .sum()
            .sort_values('Date')
        )

    # Write single-sheet output
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        sheet_name = 'All_Months'

        # Combined data first:
        # - If Schlüssel is parsable datetime, it's already formatted as dd.mm.yyyy HH:MM in the label
        # - Otherwise, keep the robust label string
        all_out = all_months_df[['Schlüssel', 'Kennzeichen', '#Pal']].copy()
        all_out.to_excel(writer, index=False, sheet_name=sheet_name, startrow=0)

        # Append analytics below combined data
        start_row = len(all_out) + 2  # blank row
        if not summary_df.empty:
            summary_df.to_excel(writer, index=False, sheet_name=sheet_name, startrow=start_row)
            start_row += len(summary_df) + 2

        if not top_by_kennzeichen.empty:
            top_by_kennzeichen.to_excel(writer, index=False, sheet_name=sheet_name, startrow=start_row)
            start_row += len(top_by_kennzeichen) + 2

        if not totals_by_month.empty:
            totals_by_month.to_excel(writer, index=False, sheet_name=sheet_name, startrow=start_row)
            start_row += len(totals_by_month) + 2

        if not totals_by_day.empty:
            totals_by_day.to_excel(writer, index=False, sheet_name=sheet_name, startrow=start_row)

    return all_months_df


# Example usage:
combined_df = workbook_to_single_all_months(
    'WE_Scheren.xlsx',
    'WE_Scheren_All_Months_Analytics.xlsx',
    top_n=10
)
print(f"Combined rows: {len(combined_df)}")