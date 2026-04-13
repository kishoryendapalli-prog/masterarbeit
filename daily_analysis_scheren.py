import os
import re
import pandas as pd
from pathlib import Path

def group_by_date_only_sheetwise(
    input_path,
    output_path,
    sep=None,
    encoding='utf-8'
):
    """
    Read Excel (all sheets) or CSV (single 'sheet'), group rows by date-only using a robust key:
    - Prefer parsed 'Schlüssel' date (ignore time),
    - else extract dd.mm.yyyy from 'Schlüssel' (e.g., '00.01.1900'),
    - else use parsed 'Datum' (ffill/bfill),
    - else extract dd.mm.yyyy from 'Datum',
    - else mark as 'Unparseable_<row>'.

    Sums '#Pal' and writes results per sheet.
    Output columns per sheet: ['date', '#Pal'].
    """

    def _extract_ddmmyyyy(s):
        m = re.search(r'(\d{2}\.\d{2}\.\d{4})', str(s))
        return m.group(1) if m else None

    input_path = Path(input_path)
    output_path = Path(output_path)

    def _process_df(df):
        required_cols = ['Schlüssel', '#Pal']
        missing = [c for c in required_cols if c not in df.columns]
        if missing:
            raise ValueError(f"Missing required columns: {missing}. Expected {required_cols}.")

        df = df.copy()

        # Parse pallets
        df['#Pal'] = pd.to_numeric(df['#Pal'], errors='coerce')

        # Parse dates
        sch_dt = pd.to_datetime(df['Schlüssel'], dayfirst=True, errors='coerce')
        datum_dt = pd.to_datetime(df['Datum'], dayfirst=True, errors='coerce') if 'Datum' in df.columns else None
        if datum_dt is not None:
            datum_dt = datum_dt.ffill().bfill()

        # Extract dd.mm.yyyy tokens if parsing failed
        sch_lbl = df['Schlüssel'].apply(_extract_ddmmyyyy)
        dat_lbl = df['Datum'].apply(_extract_ddmmyyyy) if 'Datum' in df.columns else None

        # Build robust date label (string)
        date = pd.Series(index=df.index, dtype='object')

        # 1) use parsed Schlüssel
        date = sch_dt.dt.floor('D').dt.strftime('%d.%m.%Y')
        # 2) fallback to extracted Schlüssel token
        date = date.where(date.notna(), sch_lbl)
        # 3) fallback to parsed Datum (ffill/bfill)
        if datum_dt is not None:
            date = date.where(date.notna(), datum_dt.dt.floor('D').dt.strftime('%d.%m.%Y'))
        # 4) fallback to extracted Datum token
        if dat_lbl is not None:
            date = date.where(date.notna(), dat_lbl)
        # 5) final fallback: stable placeholder
        date = date.fillna(pd.Series('Unparseable_', index=df.index) + df.index.astype(str))
        df['date'] = date

        # Drop only rows where pallets are missing
        df = df.dropna(subset=['#Pal'])

        grouped = (
            df.groupby(['date'], as_index=False)['#Pal']
              .sum()
        )

        # Optional sort: valid dates first by chronology, then keep tokens/placeholders
        tmp_dt = pd.to_datetime(grouped['date'], dayfirst=True, errors='coerce')
        grouped = grouped.assign(_valid=tmp_dt.notna(), _dt=tmp_dt).sort_values(['_valid', '_dt', 'date'])
        grouped = grouped[['date', '#Pal']]
        return grouped

    # Read input: Excel (all sheets) or CSV (single sheet-equivalent)
    if input_path.suffix.lower() in {'.xlsx', '.xls'}:
        sheets = pd.read_excel(input_path, sheet_name=None)
    else:
        read_kwargs = {'encoding': encoding}
        if sep is None:
            read_kwargs.update({'sep': None, 'engine': 'python'})
        else:
            read_kwargs.update({'sep': sep})
        sheets = {'data': pd.read_csv(input_path, **read_kwargs)}

    results = {}
    errors = {}

    # Process all sheets
    for sheet_name, df in sheets.items():
        try:
            results[sheet_name] = _process_df(df)
        except Exception as e:
            errors[sheet_name] = str(e)

    # Write outputs
    if output_path.suffix.lower() in {'.xlsx', '.xls'}:
        invalid = set(':\\/?*[]')
        used_names = set()

        def make_safe_name(name):
            base = ''.join('_' if c in invalid else c for c in str(name))
            base = base[:31] if len(base) > 31 else base
            n, candidate = 1, base
            while candidate in used_names or candidate.strip() == '':
                suffix = f"_{n}"
                candidate = (base[:31 - len(suffix)] + suffix)[:31]
                n += 1
            used_names.add(candidate)
            return candidate

        with pd.ExcelWriter(output_path) as writer:
            for sheet_name, res_df in results.items():
                safe_name = make_safe_name(sheet_name)
                res_df.to_excel(writer, sheet_name=safe_name, index=False)
            if errors:
                err_df = pd.DataFrame(
                    [{'Sheet': k, 'Error': v} for k, v in errors.items()]
                )
                err_df.to_excel(writer, sheet_name='Errors', index=False)
    else:
        out_dir = output_path.parent if str(output_path.parent) != '' else Path('.')
        base = output_path.stem
        ext = output_path.suffix or '.csv'
        out_sep = ';' if sep is None else sep

        os.makedirs(out_dir, exist_ok=True)

        def safe_part(name):
            return ''.join(c if c.isalnum() or c in ('-', '_') else '_' for c in str(name))

        for sheet_name, res_df in results.items():
            out_file = out_dir / f"{base}_{safe_part(sheet_name)}{ext}"
            res_df.to_csv(out_file, index=False, encoding=encoding, sep=out_sep)

        if errors:
            err_file = out_dir / f"{base}_Errors{ext}"
            pd.DataFrame(
                [{'Sheet': k, 'Error': v} for k, v in errors.items()]
            ).to_csv(err_file, index=False, encoding=encoding, sep=out_sep)

    return results


# Example usage
results = group_by_date_only_sheetwise(
    input_path='WE_Scheren.xlsx',
    output_path='daily_analysis_scheren_output.xlsx',
    sep=';'
)
print({k: v.shape for k, v in results.items()})