import re
import math
import numpy as np
import pandas as pd
from pathlib import Path

REQUIRED_COLS = ['Schlüssel', 'Kennzeichen', 'Pal']

def _group_dataframe_by_schluessel(df: pd.DataFrame) -> pd.DataFrame:
    # Validate required columns
    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        # Return empty dataframe with expected columns if sheet doesn't match schema
        return pd.DataFrame(columns=REQUIRED_COLS)

    # Include Datum if present (to recover date for time-only Schlüssel)
    keep_cols = REQUIRED_COLS + (['Datum'] if 'Datum' in df.columns else [])
    df = df[keep_cols].copy()

    # Parse and clean
    df['Pal'] = pd.to_numeric(df['Pal'], errors='coerce')
    df['Kennzeichen'] = df['Kennzeichen'].astype(str).str.strip()

    # Parse Schlüssel and Datum (may yield NaT for malformed/time-only entries)
    sch_dt = pd.to_datetime(df['Schlüssel'], dayfirst=True, errors='coerce')
    datum_dt = pd.to_datetime(df['Datum'], dayfirst=True, errors='coerce').ffill().bfill() if 'Datum' in df.columns else None

    # Build a robust label for exact timestamp grouping (string):
    # 1) prefer parsed Schlüssel as "dd.mm.yyyy HH:MM"
    label = sch_dt.dt.strftime('%d.%m.%Y %H:%M')

    # 2) fallback: extract dd.mm.yyyy and time tokens from Schlüssel
    sch_str = df['Schlüssel'].astype(str)
    sch_date_tok = sch_str.str.extract(r'(\d{2}\.\d{2}\.\d{4})', expand=False)
    sch_time_tok = sch_str.str.extract(r'(\d{2}:\d{2}(?::\d{2})?)', expand=False)
    sch_fallback = pd.Series(np.where(
        sch_date_tok.notna() & sch_time_tok.notna(),
        sch_date_tok + ' ' + sch_time_tok,
        sch_date_tok
    ), index=df.index)

    label = label.where(label.notna(), sch_fallback)

    # 3) fallback: use Datum (parsed or token) + time from Schlüssel if available
    if datum_dt is not None:
        datum_fmt = datum_dt.dt.strftime('%d.%m.%Y')
        datum_tok = df['Datum'].astype(str).str.extract(r'(\d{2}\.\d{2}\.\d{4})', expand=False)
        datum_fallback_date = datum_fmt.where(datum_fmt.notna(), datum_tok)
        datum_fallback = pd.Series(np.where(
            datum_fallback_date.notna() & sch_time_tok.notna(),
            datum_fallback_date + ' ' + sch_time_tok,
            datum_fallback_date
        ), index=df.index)
        label = label.where(label.notna(), datum_fallback)

    # 4) final fallback: stable placeholder per row
    label = label.fillna(pd.Series('Unparseable_', index=df.index) + df.index.astype(str))

    # Use robust label as Schlüssel for grouping
    df['Schlüssel'] = label

    # Drop only rows where pallets or Kennzeichen are missing (never drop on Schlüssel)
    df = df.dropna(subset=['Pal', 'Kennzeichen'])

    # Group by robust Schlüssel label (exact timestamp bucket) and Kennzeichen, sum pallets
    grouped = (
        df.groupby(['Schlüssel', 'Kennzeichen'], as_index=False)['Pal']
          .sum()
          .sort_values(['Schlüssel', 'Kennzeichen'])
    )

    return grouped


def workbook_to_single_all_months(
    input_path: str,
    output_path: str,
    top_n: int = 10,
    max_trips_per_day: int = 24  # user-configurable max trips per day
):
    """
    Read all sheets in an Excel file, group by robust 'Schlüssel' label and 'Kennzeichen',
    sum 'Pal', and write:
      - All_Months: combined grouped data + minimal global analytics
      - By_Day: per-day Trips, Pal, and Utilization (sorted chronologically)
      - By_Month: monthly summary (essential metrics only) + Top N Kennzeichen per month
    Removed (not computed, not written):
      Max_Pal_Day, Min_Pal_in_a_Day, Min_Pal_Day, Median_Pal_per_Day,
      Max_Trips_in_a_Day, Max_Trips_Day, Avg_Trips_per_Day, Utilization_avg_daily
    Also writes 'Max Trips per Day' and 'Number of Trucks' at N2 in all sheets.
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

    # Prepare analytics containers
    summary_df = pd.DataFrame(columns=['Metric', 'Value'])
    top_by_kennzeichen = pd.DataFrame(columns=['Kennzeichen', 'Pal'])
    totals_by_month = pd.DataFrame(columns=['Month', 'Pal'])
    totals_by_day = pd.DataFrame(columns=['Date_dt', 'Date', 'Pal'])
    by_day_df = pd.DataFrame(columns=['Date', 'Trips', 'Pal', 'Utilization'])
    monthly_summary_df = pd.DataFrame()
    monthly_top_kennzeichen_df = pd.DataFrame()

    if not all_months_df.empty:
        # Derive Date and Month from robust Schlüssel label
        sch_parsed = pd.to_datetime(all_months_df['Schlüssel'], dayfirst=True, errors='coerce')
        sch_date_tok = all_months_df['Schlüssel'].astype(str).str.extract(r'(\d{2}\.\d{2}\.\d{4})', expand=False)

        # Date label for display
        date_label = sch_parsed.dt.floor('D').dt.strftime('%d.%m.%Y')
        date_label = date_label.where(date_label.notna(), sch_date_tok)
        date_label = date_label.fillna(pd.Series('Unparseable_', index=all_months_df.index) + all_months_df.index.astype(str))
        all_months_df['Date'] = date_label

        # True datetime for grouping/sorting
        all_months_df['Date_dt'] = pd.to_datetime(all_months_df['Date'], dayfirst=True, errors='coerce')

        # Month label: prefer parsed YYYY-MM; else derive from dd.mm.yyyy token; else 'Unparseable'
        month_parsed = sch_parsed.dt.to_period('M').astype(str)
        month_tok = pd.Series(np.where(
            sch_date_tok.notna(),
            sch_date_tok.str.slice(6, 10) + '-' + sch_date_tok.str.slice(3, 5),
            None
        ), index=all_months_df.index)
        month_label = month_parsed.where(month_parsed.notna(), month_tok).fillna('Unparseable')
        all_months_df['Month'] = month_label

        # Global aggregates (minimal)
        total_pallets = int(all_months_df['Pal'].sum())
        total_rows = int(len(all_months_df))

        # Daily pallets (chronological) for global averages and By_Day
        totals_by_day = (
            all_months_df.groupby('Date_dt', as_index=False)['Pal']
            .sum()
            .sort_values('Date_dt')
        )
        totals_by_day['Date'] = totals_by_day['Date_dt'].dt.strftime('%d.%m.%Y')

        # Trips per day for By_Day
        trips_by_day = (
            all_months_df.groupby('Date_dt')
            .size()
            .reset_index(name='Trips')
            .sort_values('Date_dt')
        )

        unique_days = int(totals_by_day['Date_dt'].nunique())
        avg_pallets_per_day = float(totals_by_day['Pal'].mean()) if unique_days > 0 else 0.0

        # Global summary: include essential metrics only
        summary_df = pd.DataFrame({
            'Metric': [
                'Overall Total Pallets',
                'Total Grouped Events (rows)',
                'Unique Days',
                'Average Pallets per Day'
            ],
            'Value': [
                total_pallets,
                total_rows,
                unique_days,
                round(avg_pallets_per_day, 2)
            ]
        })

        # Totals by Kennzeichen (Top N)
        top_by_kennzeichen = (
            all_months_df.groupby('Kennzeichen', as_index=False)['Pal']
            .sum()
            .sort_values('Pal', ascending=False)
            .head(top_n)
        )

        # Totals by Month (simple sum)
        totals_by_month = (
            all_months_df.groupby('Month', as_index=False)['Pal']
            .sum()
            .sort_values('Month')
        )

        # By_Day — count trips and daily utilization; sorted by Date_dt
        by_day_df = trips_by_day.merge(totals_by_day[['Date_dt', 'Date', 'Pal']], on='Date_dt', how='left')
        by_day_df['Utilization'] = (by_day_df['Trips'] / max_trips_per_day).round(4)  # percentage format on write

        # Monthly summary analytics (essential only)
        trips_per_month = all_months_df.groupby('Month').size().rename('Trips')
        days_per_month = all_months_df.groupby('Month')['Date_dt'].nunique().rename('Days_with_data')
        pallets_per_month = all_months_df.groupby('Month')['Pal'].sum().rename('Pal_total')

        monthly_summary_df = (
            pd.concat([trips_per_month, days_per_month, pallets_per_month], axis=1)
            .reset_index()
            .sort_values('Month')
        )

        # Derived monthly metrics (keep only essential)
        d = monthly_summary_df['Days_with_data'].replace(0, np.nan)
        monthly_summary_df['Avg_Pal_per_Day'] = (monthly_summary_df['Pal_total'] / d).round(2)
        monthly_summary_df['Avg_Pal_per_Trip'] = (monthly_summary_df['Pal_total'] / monthly_summary_df['Trips'].replace(0, np.nan)).round(2)
        monthly_summary_df['Utilization_total'] = (monthly_summary_df['Trips'] / (max_trips_per_day * d)).round(4)

        # Replace NaN from divisions by zero
        monthly_summary_df[['Avg_Pal_per_Day', 'Avg_Pal_per_Trip', 'Utilization_total']] = \
            monthly_summary_df[['Avg_Pal_per_Day', 'Avg_Pal_per_Trip', 'Utilization_total']].fillna(0)

        # Monthly Top N Kennzeichen (by Pal) with trips (no extra metrics)
        monthly_top_kennzeichen_df = (
            all_months_df.groupby(['Month', 'Kennzeichen'])
            .agg(Pal=('Pal', 'sum'), Trips=('Kennzeichen', 'size'))
            .reset_index()
        )
        monthly_top_kennzeichen_df = monthly_top_kennzeichen_df.sort_values(['Month', 'Pal'], ascending=[True, False])
        monthly_top_kennzeichen_df = monthly_top_kennzeichen_df.groupby('Month').head(top_n)

    # Write output: three sheets
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # Helper: the two-line config to place at N2 in all sheets
        number_of_trucks = int(math.ceil(max_trips_per_day / 3.0))
        config_df = pd.DataFrame({
            'Metric': ['Max Trips per Day', 'Number of Trucks'],
            'Value': [max_trips_per_day, number_of_trucks]
        })

        # All_Months sheet
        sheet_name = 'All_Months'
        all_out = all_months_df[['Schlüssel', 'Kennzeichen', 'Pal']].copy()
        if not all_out.empty:
            sch_out_dt = pd.to_datetime(all_out['Schlüssel'], dayfirst=True, errors='coerce')
            formatted = sch_out_dt.dt.strftime('%d.%m.%Y %H:%M')
            all_out['Schlüssel'] = formatted.where(formatted.notna(), all_out['Schlüssel'])
        all_out.to_excel(writer, index=False, sheet_name=sheet_name, startrow=0)
        # Append minimal global analytics below combined data
        start_row = len(all_out) + 2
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
            totals_by_day[['Date', 'Pal']].to_excel(writer, index=False, sheet_name=sheet_name, startrow=start_row)

        # Monthly summary at F2 in All_Months (essential columns only)
        monthly_all_months_start_row = 1
        monthly_all_months_start_col = 5
        if not monthly_summary_df.empty:
            monthly_summary_df.to_excel(
                writer, index=False, sheet_name=sheet_name,
                startrow=monthly_all_months_start_row, startcol=monthly_all_months_start_col
            )

        # Place config at N2 in All_Months
        config_df.to_excel(writer, index=False, sheet_name=sheet_name, startrow=1, startcol=13)

        # By_Day sheet — sorted by Date_dt; write even if empty so config can be placed
        if not by_day_df.empty:
            by_day_df[['Date', 'Trips', 'Pal', 'Utilization']].to_excel(writer, index=False, sheet_name='By_Day', startrow=0)
        else:
            pd.DataFrame(columns=['Date', 'Trips', 'Pal', 'Utilization']).to_excel(writer, index=False, sheet_name='By_Day', startrow=0)
        # Place config at N2 in By_Day
        config_df.to_excel(writer, index=False, sheet_name='By_Day', startrow=1, startcol=13)

        # By_Month sheet — monthly summary + Top N Kennzeichen per month
        if not monthly_summary_df.empty:
            monthly_summary_df.to_excel(writer, index=False, sheet_name='By_Month', startrow=0)
            start_row_month = len(monthly_summary_df) + 2
            if not monthly_top_kennzeichen_df.empty:
                monthly_top_kennzeichen_df.to_excel(writer, index=False, sheet_name='By_Month', startrow=start_row_month)
        elif not monthly_top_kennzeichen_df.empty:
            monthly_top_kennzeichen_df.to_excel(writer, index=False, sheet_name='By_Month', startrow=0)
        else:
            pd.DataFrame(columns=['Month', 'Trips', 'Days_with_data', 'Pal_total',
                                  'Avg_Pal_per_Day', 'Avg_Pal_per_Trip', 'Utilization_total']).to_excel(
                writer, index=False, sheet_name='By_Month', startrow=0
            )
        # Place config at N2 in By_Month
        config_df.to_excel(writer, index=False, sheet_name='By_Month', startrow=1, startcol=13)

        # Apply percentage number format using openpyxl
        wb = writer.book

        # By_Day sheet: format 'Utilization' as %
        if 'By_Day' in writer.sheets and not by_day_df.empty:
            ws_day = writer.sheets['By_Day']
            header_row = 1
            data_start = 2
            data_end = 1 + len(by_day_df)
            util_col = None
            for c in range(1, ws_day.max_column + 1):
                if ws_day.cell(row=header_row, column=c).value == 'Utilization':
                    util_col = c
                    break
            if util_col is not None:
                for r in range(data_start, data_end + 1):
                    ws_day.cell(row=r, column=util_col).number_format = '0.00%'

        # By_Month sheet: format 'Utilization_total' as %
        if 'By_Month' in writer.sheets and not monthly_summary_df.empty:
            ws_month = writer.sheets['By_Month']
            header_row = 1
            data_start = 2
            data_end = 1 + len(monthly_summary_df)
            header_to_col = {}
            for c in range(1, ws_month.max_column + 1):
                header_to_col[ws_month.cell(row=header_row, column=c).value] = c
            if 'Utilization_total' in header_to_col:
                col_num = header_to_col['Utilization_total']
                for r in range(data_start, data_end + 1):
                    ws_month.cell(row=r, column=col_num).number_format = '0.00%'

    return all_months_df


# Example usage:
if __name__ == "__main__":
    # Read max trips per day from user input
    max_trips = int(input("Enter max number of trips per day (default 24): ").strip() or "24")
    combined_df = workbook_to_single_all_months(
        'WA_dormagen.xlsx',
        'WA_dormagen_All_Months_Analytics.xlsx',
        top_n=10,
        max_trips_per_day=max_trips
    )
    print(f"Combined rows: {len(combined_df)}")