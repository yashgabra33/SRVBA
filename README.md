# Bench Exception Report

A lightweight benchmark reconciliation tool for Streamlit and command-line workflows.

## Project structure

- `app.py` - Streamlit frontend for uploading local and master bench Excel files and viewing exception dashboards.
- `Bench_agent.py` - Command-line wrapper for loading bench data, running checks, and exporting a formatted Excel report.
- `bench_utils.py` - Shared utilities for data normalization, exception detection, and Excel report generation.

## Features

- Detects these exception types:
  - `EXTRA_IN_MASTER`
  - `SUDDEN_RELEASE`
  - `STATUS_MISMATCH`
  - `RM_STATUS_MISMATCH`
- Filters bench records by `Resource End Date`.
- Produces a downloadable formatted Excel report.
- Provides Streamlit charts and filtered exception tables.
- Supports CLI execution for automation.

## Requirements

- Python 3.10+
- `pandas`
- `streamlit`
- `plotly`
- `openpyxl`

Install dependencies with:

```bash
python3 -m pip install pandas streamlit plotly openpyxl
```

## Run the Streamlit app

From the project root:

```bash
streamlit run app.py
```

Then open the local URL shown by Streamlit and upload the two bench Excel files.

## Run the CLI

Use the command-line tool to generate a report without the UI:

```bash
python3 Bench_agent.py \
  --local Synthetic_Bench_Local\ _Repo.xlsx \
  --master "synthetic_overall_bench (1).xlsx" \
  --date 2026-05-22 \
  --output bench_exceptions_20260522.xlsx
```

## Notes

- `bench_utils.py` centralizes the reconciliation logic and Excel formatting to keep `app.py` and `Bench_agent.py` aligned.
- The CLI defaults to the dataset files in the project root if input paths are not provided.
