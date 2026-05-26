from __future__ import annotations
from pathlib import Path
import pandas as pd

EXCEL_EXTENSIONS = ('.xlsx', '.xls', '.xlsm')


def list_excel_files(directory: Path | str = '.') -> list[str]:
    directory = Path(directory)
    return [p.name for p in sorted(directory.iterdir()) if p.suffix.lower() in EXCEL_EXTENSIONS]


def get_excel_sheets(file_path: Path | str) -> list[str]:
    file_path = Path(file_path)
    if not file_path.exists():
        raise FileNotFoundError(f'Archivo no encontrado: {file_path}')
    return pd.ExcelFile(file_path).sheet_names


def parse_duration_to_seconds(duration_series: pd.Series) -> pd.Series:
    duration = pd.to_timedelta(duration_series.astype(str).str.strip(), errors='coerce')
    return duration.dt.total_seconds()


def clean_sheet_data(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    if 'Date' in df.columns:
        df['Date'] = pd.to_datetime(df['Date'], errors='coerce')

    duration_columns = [col for col in df.columns if 'duration' in col.lower()]
    for col in duration_columns:
        df[f'{col} (seconds)'] = parse_duration_to_seconds(df[col])

    for col in df.columns:
        if col == 'Date':
            continue
        if df[col].dtype == object:
            cleaned = df[col].astype(str).str.replace(',', '.', regex=False).str.strip()
            df[col] = pd.to_numeric(cleaned, errors='coerce')

    numeric_cols = df.select_dtypes(include='number').columns
    if len(numeric_cols) > 0:
        df[numeric_cols] = df[numeric_cols].fillna(0)

    return df


def load_sheet(file_path: Path | str, sheet_name: str) -> pd.DataFrame:
    file_path = Path(file_path)
    if not file_path.exists():
        raise FileNotFoundError(f'Archivo no encontrado: {file_path}')
    return pd.read_excel(file_path, sheet_name=sheet_name)


def load_and_clean_sheet(file_path: Path | str, sheet_name: str) -> pd.DataFrame:
    raw_df = load_sheet(file_path, sheet_name)
    return clean_sheet_data(raw_df)


def load_aggregated_visits_from_todos(file_path: Path | str) -> pd.DataFrame:
    df = load_and_clean_sheet(file_path, 'Aggregated_Data_for_Site')
    if 'Date' not in df.columns:
        raise ValueError('La hoja Aggregated_Data_for_Site no contiene columna Date.')
    visits_cols = [col for col in df.columns if isinstance(col, str) and col.endswith(' - Visits')]
    if not visits_cols:
        raise ValueError('No se encontraron columnas con "- Visits" en Aggregated_Data_for_Site.')
    return df[['Date', *visits_cols]].copy()


def load_vb_total_visits(file_path: Path | str) -> pd.DataFrame:
    df = load_and_clean_sheet(file_path, 'Total')
    if 'Date' not in df.columns or 'Visits' not in df.columns:
        raise ValueError('La hoja Total debe contener las columnas Date y Visits.')
    return df[['Date', 'Visits']].rename(columns={'Visits': 'AW_VB Total - Visits'}).copy()


def load_unique_visitors_from_todos(file_path: Path | str) -> pd.DataFrame:
    df = load_and_clean_sheet(file_path, 'Aggregated_Data_for_Site')
    if 'Date' not in df.columns:
        raise ValueError('La hoja Aggregated_Data_for_Site no contiene columna Date.')
    unique_columns = [col for col in df.columns if isinstance(col, str) and 'Unique Visitors' in col]
    if not unique_columns:
        raise ValueError('No se encontraron columnas con "Unique Visitors" en Aggregated_Data_for_Site.')
    return df[['Date', *unique_columns]].copy()


def load_vb_unique_visitors(file_path: Path | str) -> pd.DataFrame:
    df = load_and_clean_sheet(file_path, 'Total')
    if 'Date' not in df.columns or 'Unique Visitors' not in df.columns:
        raise ValueError('La hoja Total debe contener las columnas Date y Unique Visitors.')
    return df[['Date', 'Unique Visitors']].rename(columns={'Unique Visitors': 'AW_VB Total - Unique Visitors'}).copy()


def sum_unique_visitors_from_todos(file_path: Path | str) -> pd.DataFrame:
    df = load_unique_visitors_from_todos(file_path)
    sum_series = df.drop(columns=['Date']).sum().rename('sum')
    return sum_series.reset_index().rename(columns={'index': 'series'})


def sum_vb_unique_visitors(file_path: Path | str) -> pd.DataFrame:
    df = load_vb_unique_visitors(file_path)
    total = df['AW_VB Total - Unique Visitors'].sum()
    return pd.DataFrame({
        'series': ['AW_VB Total - Unique Visitors'],
        'sum': [total],
    })


def load_metrics_table_from_todos(file_path: Path | str) -> pd.DataFrame:
    file_path = Path(file_path)
    site_sheets = [
        sheet_name
        for sheet_name in get_excel_sheets(file_path)
        if sheet_name not in {'Report Details', 'Aggregated_Data_for_Site'}
    ]

    metrics_rows = []
    for sheet_name in site_sheets:
        df = load_and_clean_sheet(file_path, sheet_name)
        desktop_share = df['Desktop Share'].mean() * 100 if 'Desktop Share' in df.columns else 0
        metrics_rows.append({
            'Source': sheet_name,
            'Avg. Visit Duration (s)': (
                df['Avg. Visit Duration (seconds)'].mean()
                if 'Avg. Visit Duration (seconds)' in df.columns
                else (df['Avg. Visit Duration'].mean() if 'Avg. Visit Duration' in df.columns else 0)
            ),
            'Pages / Visit': df['Pages / Visit'].mean() if 'Pages / Visit' in df.columns else 0,
            'Average Bounce Rate (%)': df['Bounce Rate'].mean() * 100 if 'Bounce Rate' in df.columns else 0,
            'Desktop %': desktop_share,
            'Mobile %': 100 - desktop_share,
        })

    return pd.DataFrame(metrics_rows)


def load_metrics_table_from_vb(file_path: Path | str) -> pd.DataFrame:
    df = load_and_clean_sheet(file_path, 'Total')
    desktop_df = load_and_clean_sheet(file_path, 'Desktop')
    mobile_df = load_and_clean_sheet(file_path, 'MobileWeb')

    duration = df['Avg. Visit Duration (seconds)'].mean() if 'Avg. Visit Duration (seconds)' in df.columns else (df['Avg. Visit Duration'].mean() if 'Avg. Visit Duration' in df.columns else 0)
    pages = df['Pages / Visit'].mean() if 'Pages / Visit' in df.columns else 0
    bounce = df['Bounce Rate'].mean() * 100 if 'Bounce Rate' in df.columns else 0
    total_visits = desktop_df['Visits'] + mobile_df['Visits'] if 'Visits' in desktop_df.columns and 'Visits' in mobile_df.columns else pd.Series(dtype=float)
    desktop_share = ((desktop_df['Visits'] / total_visits).mean() * 100) if not total_visits.empty else (df['Desktop Share'].mean() * 100 if 'Desktop Share' in df.columns else 0)
    mobile_share = 100 - desktop_share

    metrics_dict = {
        'Source': ['AW_VB'],
        'Avg. Visit Duration (s)': [duration],
        'Pages / Visit': [pages],
        'Average Bounce Rate (%)': [bounce],
        'Desktop %': [desktop_share],
        'Mobile %': [mobile_share],
    }
    return pd.DataFrame(metrics_dict)


def load_site_performance_frames_from_todos(file_path: Path | str) -> dict[str, pd.DataFrame]:
    file_path = Path(file_path)
    site_sheets = [
        sheet_name
        for sheet_name in get_excel_sheets(file_path)
        if sheet_name not in {'Report Details', 'Aggregated_Data_for_Site'}
    ]

    site_frames: dict[str, pd.DataFrame] = {}
    for sheet_name in site_sheets:
        df = load_and_clean_sheet(file_path, sheet_name)
        site_frames[sheet_name] = df.copy()
    return site_frames


def load_vb_performance_frame(file_path: Path | str) -> pd.DataFrame:
    return load_and_clean_sheet(file_path, 'Total').copy()


def summarize_df(df: pd.DataFrame) -> pd.DataFrame:
    numeric_df = df.select_dtypes(include='number')
    summary = numeric_df.agg(['count', 'mean', 'min', 'max']).T
    summary = summary.rename(columns={
        'count': 'count',
        'mean': 'mean',
        'min': 'min',
        'max': 'max',
    })
    if 'Date' in df.columns:
        summary['start_date'] = df['Date'].min()
        summary['end_date'] = df['Date'].max()
    return summary.reset_index().rename(columns={'index': 'metric'})
