import math
import pandas as pd

def group_daily_trips_csv(
    input_csv_path,
    output_csv_path,
    sep=None,              # e.g., ';' for German-style CSVs; None tries to infer
    encoding='utf-8',      # change to 'utf-8-sig' or 'cp1252' if needed
    capacity_per_trip=22,
    max_trips=24,
    monthly_truck_cost=146000,  # total monthly budget (EUR)
    working_days=None,          # if None, uses number of days with trips
):
    # Read input (supports .xlsx/.xls and .csv)
    read_kwargs = {'encoding': encoding}
    if sep is None:
        read_kwargs.update({'sep': None, 'engine': 'python'})
    else:
        read_kwargs.update({'sep': sep})

    if str(input_csv_path).lower().endswith(('.xlsx', '.xls')):
        df = pd.read_excel(input_csv_path, sheet_name=0)
    else:
        df = pd.read_csv(input_csv_path, **read_kwargs)

    # Detect input column names (accept German or English)
    if 'Datum' in df.columns:
        date_col_in = 'Datum'
    elif 'Date' in df.columns:
        date_col_in = 'Date'
    elif 'date' in df.columns:
        date_col_in = 'date'
    else:
        raise ValueError("Missing date column. Expected 'Datum', date or 'Date'.")

    if 'Anzahl Paletten' in df.columns:
        items_col_in = 'Anzahl Paletten'
    elif 'Items' in df.columns:
        items_col_in = 'Items'
    elif 'Daily Items' in df.columns:
        items_col_in = 'Daily Items'
    elif '#Pal' in df.columns:
        items_col_in = '#Pal'
    else:
        raise ValueError("Missing items column. Expected 'Anzahl Paletten', 'Items', '#Pal' or 'Daily Items'.")

    # Parse and clean
    df[date_col_in] = pd.to_datetime(df[date_col_in], dayfirst=True, errors='coerce')
    df = df.dropna(subset=[date_col_in])
    df[items_col_in] = pd.to_numeric(df[items_col_in], errors='coerce').fillna(0)

    # Group by date and sum items
    daily = (
        df.groupby(df[date_col_in].dt.date)[items_col_in]
          .sum()
          .reset_index()
          .rename(columns={date_col_in: 'Date', items_col_in: 'Daily Items'})
          .sort_values('Date')
    )

    # Build per-day schedule with carry-over (only full trucks go out)
    rows = []
    carry_in = 0
    storage_cost_per_item = 2.22  # cost per item to store per day
    for _, r in daily.iterrows():
        date_str = pd.to_datetime(r['Date']).strftime('%d.%m.%Y')
        daily_items = int(r['Daily Items'])
        total_available = carry_in + daily_items

        # Full-truck logic: only ship complete trucks
        trips = min(total_available // capacity_per_trip, max_trips)
        shipped = trips * capacity_per_trip
        remaining = total_available - shipped

        storage_cost = round(remaining * storage_cost_per_item, 2)

        rows.append({
            'Date': date_str,
            'Daily Items': daily_items,
            'Carry-in': carry_in,
            'Total Available': total_available,
            'Trips': trips,
            'Shipped': shipped,
            'Remaining': remaining,
            'Storage Cost': storage_cost,
        })

        carry_in = remaining  # carry remainder to next day

    report = pd.DataFrame(rows)

    # Working days used (default: count days with trips) and daily budget
    days = len(report)
    wd_used = working_days if (working_days is not None and working_days > 0) else max(1, int((report['Trips'] > 0).sum()))
    daily_budget = (monthly_truck_cost / wd_used) if wd_used > 0 else 0.0

    # Average trip cost per day and Truck cost per day
    report['Average trip cost'] = report['Trips'].apply(lambda t: round(daily_budget / t, 2) if t > 0 else 0.0)
    report['Truck cost'] = (report['Trips'] * report['Average trip cost']).round(2)

    # ---- Summary section appended at the end of the sheet ----
    total_daily_items = int(report['Daily Items'].sum()) if days else 0
    total_trips = int(report['Trips'].sum()) if days else 0
    total_shipped = int(report['Shipped'].sum()) if days else 0
    final_remaining = int(report['Remaining'].iloc[-1]) if days else 0
    avg_trips_per_day = round(total_trips / days, 2) if days else 0
    total_trip_capacity = total_trips * capacity_per_trip
    avg_utilization = round(total_shipped / total_trip_capacity, 4) if total_trip_capacity else 0
    days_at_max = int((report['Trips'] == max_trips).sum()) if days else 0
    max_shipped = int(report['Shipped'].max()) if days else 0
    max_remaining = int(report['Remaining'].max()) if days else 0
    total_storage_cost = round(report['Storage Cost'].sum(), 2) if days else 0
    mean_avg_trip_cost = round(report['Average trip cost'].replace(0, pd.NA).dropna().mean(), 2) if days else 0
    total_truck_cost = round(report['Truck cost'].sum(), 2) if days else 0

    spacer = {
        'Date': '', 'Daily Items': '', 'Carry-in': '', 'Total Available': '',
        'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '',
        'Average trip cost': '', 'Truck cost': ''
    }
    summary_rows = [
        {'Date': 'Summary: Cost per Item per Day',   'Daily Items': storage_cost_per_item, 'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Capacity per Trip',       'Daily Items': capacity_per_trip,     'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Max Trips per Day',       'Daily Items': max_trips,             'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Working Days Used',       'Daily Items': wd_used,               'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Daily Truck Budget',      'Daily Items': '',                    'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': round(daily_budget, 2), 'Truck cost': ''},
        {'Date': 'Summary: Total Daily Items',       'Daily Items': total_daily_items,     'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Total Trips',             'Daily Items': total_trips,           'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Total Shipped',           'Daily Items': total_shipped,         'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Final Remaining',         'Daily Items': final_remaining,       'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Avg Trips per Day',       'Daily Items': avg_trips_per_day,     'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Avg Utilization',         'Daily Items': avg_utilization,       'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Days at Max Trips',       'Daily Items': days_at_max,           'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Mean Avg Trip Cost (days with trips)', 'Daily Items': '', 'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': mean_avg_trip_cost, 'Truck cost': ''},
        {'Date': 'Summary: Total Storage Cost',      'Daily Items': '', 'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': total_storage_cost, 'Average trip cost': '', 'Truck cost': ''},
        {'Date': 'Summary: Total Truck Cost',        'Daily Items': '', 'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': total_truck_cost},
        {'Date': 'Summary: Monthly Truck Cost Budget','Daily Items': '',                   'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': '', 'Average trip cost': '', 'Truck cost': monthly_truck_cost},
    ]

    output_df = pd.concat([report, pd.DataFrame([spacer]), pd.DataFrame(summary_rows)], ignore_index=True)

    # Write to CSV or Excel based on output path
    out_sep = ';' if sep is None else sep
    if str(output_csv_path).lower().endswith(('.xlsx', '.xls')):
        output_df.to_excel(output_csv_path, index=False)
    else:
        output_df.to_csv(output_csv_path, index=False, encoding=encoding, sep=out_sep)

    return output_df

# Example usage:
report_df = group_daily_trips_csv('daily_analysis_scheren_output.xlsx', 'Output-March-cost.xlsx', sep=';')
print(report_df)