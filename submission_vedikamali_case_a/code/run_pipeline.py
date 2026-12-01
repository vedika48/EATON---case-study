"""Single-command end-to-end runner for the Case A AP Payment Pipeline.

Usage:
    python submission_yourname_case_a/code/run_pipeline.py
    python run_pipeline.py  (from inside code/)
"""

from __future__ import annotations

import argparse
import sqlite3
import sys
from pathlib import Path

CODE_DIR = Path(__file__).resolve().parent
if str(CODE_DIR) not in sys.path:
    sys.path.insert(0, str(CODE_DIR))

from analytics import compute_kpis
from etl import run_etl
from workbook_builder import build_workbook


def export_target_model(etl, analytics, output_dir: Path) -> None:
    """Persist cleaned dimensional tables to CSV and SQLite for downstream BI/SQL."""
    output_dir.mkdir(parents=True, exist_ok=True)
    tables = {
        "dim_company": etl.dim_company,
        "dim_vendor": etl.dim_vendor,
        "dim_fx_rates": etl.dim_fx_rates,
        "fact_invoices": etl.fact_invoices,
        "fact_payments": etl.fact_payments,
        "reconciliation_summary": etl.reconciliation,
        "dq_findings": etl.dq_findings,
        "duplicate_pairs": analytics.duplicate_pairs,
        "kpi_segment_monthly": analytics.kpi_segment_pct,
        "kpi_entity_monthly": analytics.kpi_entity_pct,
    }
    db_path = output_dir / "ap_warehouse.db"
    with sqlite3.connect(db_path) as conn:
        for name, df in tables.items():
            df.to_csv(output_dir / f"{name}.csv", index=False)
            df.to_sql(name, conn, if_exists="replace", index=False)


def main() -> None:
    parser = argparse.ArgumentParser(description="Run Case A AP ETL & KPI pipeline.")
    parser.add_argument("--input-dir", default=None, help="Path to raw input_data/ folder.")
    parser.add_argument(
        "--candidate-name",
        default="Finance Data Engineering Candidate (Update Your Name)",
        help="Candidate name written to Submission tab.",
    )
    args = parser.parse_args()

    submission_dir = CODE_DIR.parent
    output_dir = CODE_DIR / "output"
    workbook_path = submission_dir / "Case_A_Results.xlsx"

    etl = run_etl(args.input_dir)
    analytics = compute_kpis(etl)
    export_target_model(etl, analytics, output_dir)
    build_workbook(workbook_path, etl, analytics, candidate_name=args.candidate_name)

    print("=== CASE A ETL RECONCILIATION ===")
    print(etl.reconciliation.to_string(index=False))
    print("\n=== ON-TIME PAYMENT % BY SEGMENT (JAN-JUN 2026) ===")
    pct_display = analytics.kpi_segment_pct.copy()
    for c in pct_display.columns[1:]:
        pct_display[c] = pct_display[c].map(lambda x: f"{x:.1%}")
    print(pct_display.to_string(index=False))
    print("\n=== DUPLICATE-INVOICE EXPOSURE ===")
    ds = analytics.duplicate_summary
    print(f"Duplicate bills: {ds['duplicate_count']}")
    print(f"Total USD exposure: ${ds['total_exposure_usd']:,.2f}")
    print(f"Already double-paid: {ds['already_paid_count']} (${ds['already_paid_usd']:,.2f} USD)")
    print(f"\nOutputs written to: {output_dir}")
    print(f"Workbook written to: {workbook_path}")


if __name__ == "__main__":
    main()
