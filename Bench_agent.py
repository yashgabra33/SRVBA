"""Command-line bench reconciliation tool.

This script loads local and master bench files, filters by a target end date,
identifies exceptions, and writes a formatted Excel report.
"""

from __future__ import annotations

from argparse import ArgumentParser
from datetime import date
from pathlib import Path
import sys

import pandas as pd

from bench_utils import (
    EMP_ID,
    RM_COL,
    RES_END_DATE,
    normalize_dataframe,
    filter_by_date,
    detect_exceptions,
    write_excel_report,
)


def load_data(local_path: Path, master_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Load local and master bench files and normalize expected columns."""
    if not local_path.exists():
        raise FileNotFoundError(f'Local bench file not found: {local_path}')
    if not master_path.exists():
        raise FileNotFoundError(f'Master bench file not found: {master_path}')

    local_df = pd.read_excel(local_path, dtype={EMP_ID: str})
    master_df = pd.read_excel(master_path, dtype={EMP_ID: str})
    return normalize_dataframe(local_df), normalize_dataframe(master_df)


def parse_date_input(value: str) -> date:
    """Parse a date string from CLI input."""
    try:
        return pd.Timestamp(value).date()
    except Exception as exc:
        raise ValueError(f'Invalid date format: {value}') from exc


def build_args(argv: list[str] | None = None) -> tuple[Path, Path, date, Path]:
    parser = ArgumentParser(description='Run Bench Exception Report checks from the command line.')
    parser.add_argument(
        '-l', '--local',
        type=Path,
        default=Path.cwd() / 'Synthetic_Bench_Local _Repo.xlsx',
        help='Path to the local bench Excel file.',
    )
    parser.add_argument(
        '-m', '--master',
        type=Path,
        default=Path.cwd() / 'synthetic_overall_bench (1).xlsx',
        help='Path to the master bench Excel file.',
    )
    parser.add_argument(
        '-d', '--date',
        default=date.today().isoformat(),
        help='Resource End Date filter (YYYY-MM-DD). Defaults to today.',
    )
    parser.add_argument(
        '-o', '--output',
        type=Path,
        default=Path.cwd() / f'bench_exceptions_{date.today():%Y%m%d}.xlsx',
        help='Output path for the formatted Excel report.',
    )
    args = parser.parse_args(argv)
    return args.local, args.master, parse_date_input(args.date), args.output


def main(argv: list[str] | None = None) -> int:
    local_path, master_path, target_date, output_path = build_args(argv)

    print(f'Loading data from: {local_path} and {master_path}')
    local_df, master_df = load_data(local_path, master_path)

    print(f'Filtering records where {RES_END_DATE} <= {target_date}')
    local_filtered = filter_by_date(local_df, target_date)
    master_filtered = filter_by_date(master_df, target_date)

    print(f'  Local rows matched : {len(local_filtered)}')
    print(f'  Master rows matched: {len(master_filtered)}')

    print('Detecting exceptions...')
    exception_df = detect_exceptions(local_filtered, master_filtered)

    print(f'Exceptions found: {len(exception_df)}')
    if not exception_df.empty:
        print(exception_df['Exception Type'].value_counts().to_string())

    print(f'Writing formatted report to: {output_path}')
    write_excel_report(output_path, exception_df, target_date)
    print('Save complete.')
    return 0


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))
