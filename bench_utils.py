"""Shared utilities for Bench Exception Report processing.

This module centralizes the core reconciliation logic, constants, and
Excel report generation so Streamlit and CLI workflows reuse the same
validation behavior and formatting.
"""
from __future__ import annotations

from datetime import date
from io import BytesIO
from pathlib import Path
from typing import Iterable

import pandas as pd

EMP_ID = 'Emplid'
EMP_NAME = 'Employee Name'
RM_COL = 'RM'
RES_END_DATE = 'Resource End Date'
CONFIRM_DATE = 'Date For Confirm Release confirmed'
RELEASE_STATUS = 'Release Status'
RM_STATUS = 'RM Status'

EXCEPTION_TYPES = (
    'EXTRA_IN_MASTER',
    'SUDDEN_RELEASE',
    'STATUS_MISMATCH',
    'RM_STATUS_MISMATCH',
)

EXCEPTION_COLORS = {
    'EXTRA_IN_MASTER': '#f59e0b',
    'SUDDEN_RELEASE': '#ef4444',
    'STATUS_MISMATCH': '#10b981',
    'RM_STATUS_MISMATCH': '#3b82f6',
}

EXCEPTION_FILLS = {
    'EXTRA_IN_MASTER': 'FFF2CC',
    'SUDDEN_RELEASE': 'FCE4D6',
    'STATUS_MISMATCH': 'E2EFDA',
    'RM_STATUS_MISMATCH': 'DDEBF7',
}

EXCEL_HEADERS = [EMP_ID, EMP_NAME, 'Exception Type', 'Details']


def parse_date(value) -> pd.Timestamp | None:
    """Convert a value into a Timeline timestamp or return None."""
    if pd.isnull(value):
        return None
    if isinstance(value, (pd.Timestamp, date)):
        return pd.Timestamp(value)
    try:
        parsed = pd.to_datetime(value, errors='coerce')
        return parsed if not pd.isnull(parsed) else None
    except Exception:
        return None


def _clean_string_series(series: pd.Series) -> pd.Series:
    return series.fillna('').astype(str).str.strip().replace({'nan': ''})


def normalize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure the expected bench columns exist and normalize text values."""
    normalized = df.copy()
    for column in (EMP_ID, EMP_NAME, RM_COL, RES_END_DATE, CONFIRM_DATE, RELEASE_STATUS, RM_STATUS):
        if column not in normalized.columns:
            normalized[column] = None

    normalized[EMP_ID] = _clean_string_series(normalized[EMP_ID])
    normalized[RM_COL] = _clean_string_series(normalized[RM_COL])
    normalized[EMP_NAME] = _clean_string_series(normalized[EMP_NAME])
    normalized[RELEASE_STATUS] = _clean_string_series(normalized[RELEASE_STATUS])
    normalized[RM_STATUS] = _clean_string_series(normalized[RM_STATUS])
    return normalized


def filter_by_date(df: pd.DataFrame, target_date) -> pd.DataFrame:
    """Keep rows whose Resource End Date is on or before the target date."""
    effective_date = pd.Timestamp(target_date)
    end_dates = df[RES_END_DATE].apply(parse_date)
    return df[end_dates <= effective_date].copy()


def _row_key(row: pd.Series) -> tuple[str, str]:
    return (str(row[EMP_ID]).strip(), str(row[RM_COL]).strip())


def _normalize_value(value: object) -> str:
    return '' if value is None else str(value).strip()


def detect_exceptions(local_df: pd.DataFrame, master_df: pd.DataFrame) -> pd.DataFrame:
    """Detect bench reconciliation exceptions between local and master data."""
    local_df = normalize_dataframe(local_df)
    master_df = normalize_dataframe(master_df)

    local_keys = { _row_key(row) for _, row in local_df.iterrows() }
    master_keys = { _row_key(row) for _, row in master_df.iterrows() }
    common_keys = local_keys & master_keys

    local_lookup = { _row_key(row): row for _, row in local_df.iterrows() }
    exceptions: list[dict[str, object]] = []

    for _, master_row in master_df.iterrows():
        master_key = _row_key(master_row)
        if master_key not in local_keys:
            exceptions.append({
                EMP_ID: master_row[EMP_ID],
                EMP_NAME: master_row[EMP_NAME],
                'Exception Type': 'EXTRA_IN_MASTER',
                'Details': f'Found in master bench (RM={_normalize_value(master_row[RM_COL])}) but not in local repo',
            })
            continue

        if master_key not in common_keys:
            continue

        local_row = local_lookup.get(master_key)
        if local_row is None:
            continue

        # Sudden release: end date minus confirmed release date is too small.
        end_date = parse_date(master_row[RES_END_DATE])
        confirm_date = parse_date(local_row.get(CONFIRM_DATE))
        if end_date is not None and confirm_date is not None:
            days_notice = (end_date - confirm_date).days
            if days_notice < 30:
                exceptions.append({
                    EMP_ID: master_row[EMP_ID],
                    EMP_NAME: master_row[EMP_NAME],
                    'Exception Type': 'SUDDEN_RELEASE',
                    'Details': f'Resource End Date − Confirm Release Date = {days_notice} days (<30)',
                })

        # Release status mismatch.
        master_status = _normalize_value(master_row.get(RELEASE_STATUS))
        local_status = _normalize_value(local_row.get(RELEASE_STATUS))
        if master_status != local_status and not (master_status == '' and local_status == ''):
            exceptions.append({
                EMP_ID: master_row[EMP_ID],
                EMP_NAME: master_row[EMP_NAME],
                'Exception Type': 'STATUS_MISMATCH',
                'Details': f'Master="{master_status}" | Local="{local_status}"',
            })

        # RM status mismatch.
        master_rm_status = _normalize_value(master_row.get(RM_STATUS))
        local_rm_status = _normalize_value(local_row.get(RM_STATUS))
        if master_rm_status != local_rm_status and not (master_rm_status == '' and local_rm_status == ''):
            exceptions.append({
                EMP_ID: master_row[EMP_ID],
                EMP_NAME: master_row[EMP_NAME],
                'Exception Type': 'RM_STATUS_MISMATCH',
                'Details': f'Master RM="{master_rm_status}" | Local RM="{local_rm_status}"',
            })

    exception_df = pd.DataFrame(exceptions, columns=EXCEL_HEADERS)
    if not exception_df.empty:
        exception_df = exception_df.sort_values(['Exception Type', EMP_ID, EMP_NAME])
    return exception_df


def extract_delta_from_detail(detail: str) -> int | None:
    """Extract the numeric delta from a formatted detail string."""
    import re
    match = re.search(r'=\s*(\d+)\s*days', str(detail))
    return int(match.group(1)) if match else None


def build_excel_report(df: pd.DataFrame, target_date) -> bytes:
    """Build a formatted Excel report and return it as bytes."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = 'Exceptions'

    header_fill = PatternFill('solid', start_color='1F3864')
    alt_fill = PatternFill('solid', start_color='EAF0FB')
    fill_map = {key: PatternFill('solid', start_color=color) for key, color in EXCEPTION_FILLS.items()}
    border_style = Border(
        left=Side(style='thin', color='BFBFBF'),
        right=Side(style='thin', color='BFBFBF'),
        top=Side(style='thin', color='BFBFBF'),
        bottom=Side(style='thin', color='BFBFBF'),
    )

    worksheet.merge_cells('A1:D1')
    title_cell = worksheet['A1']
    title_cell.value = f'Bench Exception Report  |  Resource End Date: {target_date}'
    title_cell.font = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    title_cell.fill = header_fill
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    worksheet.row_dimensions[1].height = 28

    worksheet.merge_cells('A2:D2')
    summary_cell = worksheet['A2']
    counts = df['Exception Type'].value_counts().to_dict() if not df.empty else {}
    summary_parts = [f'{name}: {count}' for name, count in counts.items()]
    summary_cell.value = 'Total: ' + str(len(df)) + ('   |   ' + '   |   '.join(summary_parts) if summary_parts else '')
    summary_cell.font = Font(name='Arial', italic=True, size=10, color='1F3864')
    summary_cell.fill = PatternFill('solid', start_color='D9E1F2')
    summary_cell.alignment = Alignment(horizontal='center', vertical='center')
    worksheet.row_dimensions[2].height = 18

    for column_index, header_text in enumerate(EXCEL_HEADERS, start=1):
        header_cell = worksheet.cell(row=3, column=column_index, value=header_text)
        header_cell.font = Font(name='Arial', bold=True, size=10, color='FFFFFF')
        header_cell.fill = header_fill
        header_cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        header_cell.border = border_style
    worksheet.row_dimensions[3].height = 22

    for row_index, (_, row) in enumerate(df.iterrows(), start=4):
        exception_type = row['Exception Type']
        row_fill = fill_map.get(exception_type, alt_fill)
        for column_index, field in enumerate(EXCEL_HEADERS, start=1):
            cell = worksheet.cell(row=row_index, column=column_index, value=row[field])
            cell.font = Font(name='Arial', size=10)
            cell.fill = row_fill
            cell.alignment = Alignment(vertical='center', wrap_text=(column_index == 4))
            cell.border = border_style
        worksheet.row_dimensions[row_index].height = 18

    worksheet.column_dimensions['A'].width = 14
    worksheet.column_dimensions['B'].width = 26
    worksheet.column_dimensions['C'].width = 22
    worksheet.column_dimensions['D'].width = 70

    legend_sheet = workbook.create_sheet('Legend')
    legend_rows = [
        ('Exception Type', 'Description', 'Fill Color'),
        ('EXTRA_IN_MASTER', 'In master bench but missing from local repo', 'Yellow'),
        ('SUDDEN_RELEASE', 'End Date − Confirm Date < 30 days', 'Orange/Red'),
        ('STATUS_MISMATCH', 'Release Status differs between master and local', 'Green'),
        ('RM_STATUS_MISMATCH', 'RM Status differs between master and local', 'Blue'),
    ]

    for row_index, row_values in enumerate(legend_rows, start=1):
        for column_index, value in enumerate(row_values, start=1):
            cell = legend_sheet.cell(row=row_index, column=column_index, value=value)
            cell.border = border_style
            if row_index == 1:
                cell.font = Font(name='Arial', bold=True, color='FFFFFF')
                cell.fill = header_fill
            else:
                cell.font = Font(name='Arial', size=10)
                cell.fill = fill_map.get(row_values[0], PatternFill())

    for column_letter in ('A', 'B', 'C'):
        legend_sheet.column_dimensions[column_letter].width = 55 if column_letter == 'B' else 24

    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer.read()


def write_excel_report(path: Path, df: pd.DataFrame, target_date) -> None:
    """Write the formatted Excel report to disk."""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(build_excel_report(df, target_date))
