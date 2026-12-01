# Case A AP Payment Pipeline (`code/`)

## One-Command Execution

From the repository root:
```bash
python submission_yourname_case_a/code/run_pipeline.py
```

Or from inside `submission_yourname_case_a/code/`:
```bash
python run_pipeline.py
```

Optional flags:
- `--input-dir <path>`: explicitly point to `input_data/`
- `--candidate-name "<Your Name>"`: write your name into the `Submission` tab

## Automated Tests

```bash
pytest submission_yourname_case_a/code/test_pipeline.py -v
```

## Module Structure

- `etl.py`: Reads raw CSVs without mutation, cleans SAP/Oracle invoices, payments, vendors, and FX rates, and builds reconciliation + 16-item DQ logs.
- `analytics.py`: Computes Jan-Jun 2026 On-Time Payment % KPIs by segment, entity, and ERP, plus Duplicate-Invoice USD exposure.
- `workbook_builder.py`: Generates `Case_A_Results.xlsx` with native Excel charts, formatted tables, cell `B2` purpose headers, `Submission`, and `AI Declaration`.
- `run_pipeline.py`: Single-command entrypoint exporting target CSVs + SQLite (`code/output/ap_warehouse.db`) and regenerating `Case_A_Results.xlsx`.
- `test_pipeline.py`: Automated pytest verification suite.
