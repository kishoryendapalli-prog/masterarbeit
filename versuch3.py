import math
import pandas as pd

def group_daily_trips_csv(
    input_csv_path,
    output_csv_path,
    sep=None,                    # e.g., ';' for German-style CSVs; None tries to infer
    encoding='utf-8',            # change to 'utf-8-sig' or 'cp1252' if needed
    capacity_per_trip=22,
    max_trips=None,              # if None, compute minimal max trips per day automatically
    truck_monthly_cost_eur=18500,# monthly cost per truck
    trips_per_truck_per_day=3,   # each truck can do up to 3 trips/day
    months_in_period=1,          # set 1 for one calendar month; override if spanning multiple months
    allow_partial_last_day=False # True: allow last day partial truck, respecting daily cap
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
    else:
        raise ValueError("Missing date column. Expected 'Datum' or 'Date'.")

    if 'Anzahl Paletten' in df.columns:
        items_col_in = 'Anzahl Paletten'
    elif 'Items' in df.columns:
        items_col_in = 'Items'
    elif 'Daily Items' in df.columns:
        items_col_in = 'Daily Items'
    else:
        raise ValueError("Missing items column. Expected 'Anzahl Paletten', 'Items', or 'Daily Items'.")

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

    # Helper: simulate schedule given a per-day max trips cap
    def simulate_with_cap(max_trips_cap, allow_partial=False):
        rows = []
        carry_in = 0
        storage_cost_per_item = 4.44  # cost per item to store per day
        n_days = len(daily)
        for idx, r in daily.iterrows():
            date_str = pd.to_datetime(r['Date']).strftime('%d.%m.%Y')
            daily_items = int(r['Daily Items'])
            total_available = carry_in + daily_items

            # Trips limited by cap; full-truck constraint
            trips = min(total_available // capacity_per_trip, max_trips_cap)
            shipped = trips * capacity_per_trip
            remaining = total_available - shipped

            rows.append({
                'Date': date_str,
                'Daily Items': daily_items,
                'Carry-in': carry_in,
                'Total Available': total_available,
                'Trips': trips,
                'Shipped': shipped,
                'Remaining': remaining,
                'Storage Cost': round(remaining * storage_cost_per_item, 2),
            })

            carry_in = remaining

        # Optional: allow a partial truck on the last day to remove final remainder
        if allow_partial and len(rows) > 0 and rows[-1]['Remaining'] > 0:
            last_day_cap = max_trips_cap
            # Only send partial if we still have room under the daily cap
            if rows[-1]['Trips'] < last_day_cap:
                rows[-1]['Trips'] += 1
                rows[-1]['Shipped'] += rows[-1]['Remaining']
                rows[-1]['Remaining'] = 0
                rows[-1]['Storage Cost'] = 0.0

        sim_df = pd.DataFrame(rows)
        final_remaining = int(sim_df['Remaining'].iloc[-1]) if len(sim_df) else 0
        total_storage_cost = round(sim_df['Storage Cost'].sum(), 2) if len(sim_df) else 0.0
        return sim_df, final_remaining, total_storage_cost

    # Compute minimal max trips per day if not provided
    total_items = int(daily['Daily Items'].sum()) if len(daily) else 0
    unavoidable_remainder = total_items % capacity_per_trip if capacity_per_trip > 0 else 0
    target_final_remaining = 0 if (allow_partial_last_day or unavoidable_remainder == 0) else unavoidable_remainder

    if max_trips is None:
        upper_bound = math.ceil(total_items / capacity_per_trip) if capacity_per_trip > 0 else 0

        if upper_bound == 0:
            computed_max_trips = 0
            sim_df, _, _ = simulate_with_cap(computed_max_trips, allow_partial=allow_partial_last_day)
        else:
            computed_max_trips = None
            for T in range(0, upper_bound + 1):
                sim_df, final_rem, _ = simulate_with_cap(T, allow_partial=allow_partial_last_day)
                if final_rem == target_final_remaining:
                    computed_max_trips = T
                    break
            if computed_max_trips is None:
                computed_max_trips = upper_bound
                sim_df, _, _ = simulate_with_cap(computed_max_trips, allow_partial=allow_partial_last_day)
        max_trips = computed_max_trips
    else:
        sim_df, _, _ = simulate_with_cap(max_trips, allow_partial=allow_partial_last_day)

    # Build final schedule with the determined max_trips
    report = sim_df.copy()

    # ---- Summary section appended at the end of the sheet ----
    days = len(report)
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

    # Derived: minimum trucks required and total fixed truck cost (monthly)
    min_trucks_required = math.ceil(max_trips / max(1, trips_per_truck_per_day)) if days else 0
    total_fixed_truck_cost = min_trucks_required * truck_monthly_cost_eur * max(1, int(months_in_period))

    spacer = {
        'Date': '', 'Daily Items': '', 'Carry-in': '', 'Total Available': '',
        'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''
    }
    summary_rows = [
        {'Date': 'Summary: Cost per Item per Day',   'Daily Items': 4.44, 'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Capacity per Trip',       'Daily Items': capacity_per_trip,     'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Computed Max Trips per Day', 'Daily Items': max_trips,          'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Trips per Truck per Day', 'Daily Items': trips_per_truck_per_day, 'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Min Trucks Required',     'Daily Items': min_trucks_required,   'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Truck Monthly Cost (EUR)', 'Daily Items': truck_monthly_cost_eur, 'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Months in Period',        'Daily Items': months_in_period,      'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Total Fixed Truck Cost (EUR)', 'Daily Items': total_fixed_truck_cost, 'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Total Daily Items',       'Daily Items': total_daily_items,     'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Total Trips',             'Daily Items': total_trips,           'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Total Shipped',           'Daily Items': total_shipped,         'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Final Remaining',         'Daily Items': final_remaining,       'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Avg Trips per Day',       'Daily Items': avg_trips_per_day,     'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Avg Utilization',         'Daily Items': avg_utilization,       'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Summary: Days at Computed Max Trips', 'Daily Items': days_at_max,        'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Note: Unavoidable final remainder (full-truck only)', 'Daily Items': unavoidable_remainder, 'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
        {'Date': 'Note: Partial last day allowed', 'Daily Items': int(bool(allow_partial_last_day)), 'Carry-in': '', 'Total Available': '', 'Trips': '', 'Shipped': '', 'Remaining': '', 'Storage Cost': ''},
    ]

    output_df = pd.concat([report, pd.DataFrame([spacer]), pd.DataFrame(summary_rows)], ignore_index=True)

    # Write to CSV or Excel based on output path
    out_sep = ';' if sep is None else sep
    if str(output_csv_path).lower().endswith(('.xlsx', '.xls')):
        output_df.to_excel(output_csv_path, index=False)
    else:
        output_df.to_csv(output_csv_path, index=False, encoding=encoding, sep=out_sep)

    return output_df

# Example usage (one calendar month, 3 trips/truck/day, full-truck only):
report_df = group_daily_trips_csv(
    'March.xlsx',
    'Output-March-cost.xlsx',
    sep=';',
    capacity_per_trip=22,
    max_trips=None,                   # auto-compute minimal max trips per day
    truck_monthly_cost_eur=18500,     # monthly cost per truck
    trips_per_truck_per_day=3,        # each truck can do up to 3 trips/day
    months_in_period=1,               # one month
    allow_partial_last_day=False      # set True to allow a partial last-day truck within daily cap
)
print(report_df)