"""Automated verification tests for the Case A AP Payment Pipeline."""

from __future__ import annotations

import sys
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

CODE_DIR = Path(__file__).resolve().parent
if str(CODE_DIR) not in sys.path:
    sys.path.insert(0, str(CODE_DIR))

from analytics import compute_kpis
from etl import EXTRACT_DATE, run_etl


@pytest.fixture(scope="module")
def etl_res():
    return run_etl()


@pytest.fixture(scope="module")
def kpi_res(etl_res):
    return compute_kpis(etl_res)


def test_reconciliation_ties_out(etl_res):
    rec = etl_res.reconciliation
    sap_row = rec[rec["target_table"] == "fact_invoices (SAP)"].iloc[0]
    ora_row = rec[rec["target_table"] == "fact_invoices (Oracle)"].iloc[0]
    uni_row = rec[rec["target_table"] == "fact_invoices (Unified)"].iloc[0]
    pay_row = rec[rec["target_table"] == "fact_payments"].iloc[0]

    assert sap_row["rows_loaded"] + sap_row["rows_rejected"] == sap_row["rows_in"] == 1855
    assert ora_row["rows_loaded"] + ora_row["rows_rejected"] == ora_row["rows_in"] == 1168
    assert uni_row["rows_loaded"] + uni_row["rows_rejected"] == uni_row["rows_in"] == 3023
    assert pay_row["rows_loaded"] + pay_row["rows_rejected"] == pay_row["rows_in"] == 2585


def test_no_null_keys_or_dates_or_fx(etl_res):
    inv = etl_res.fact_invoices
    required = [
        "source_erp", "company_code", "invoice_id", "doc_type",
        "vendor_id_clean", "invoice_date", "due_date", "currency",
        "amount", "avg_rate", "amount_usd", "segment",
    ]
    for col in required:
        assert inv[col].isna().sum() == 0, f"Unexpected nulls in {col}"

    assert (inv["due_date"] >= inv["invoice_date"]).all()
    assert (etl_res.fact_payments["payment_date"] <= EXTRACT_DATE).all()


def test_fx_cleaning_and_scaling_fixes(etl_res):
    fx = etl_res.dim_fx_rates
    assert len(fx) == 72
    assert not fx.duplicated(subset=["rate_month", "from_currency"]).any()
    inr_apr = fx[(fx["from_currency"] == "INR") & (fx["rate_month"] == "2026-04")]["avg_rate"].iloc[0]
    assert 0.01 < inr_apr < 0.02

    inv = etl_res.fact_invoices
    assert (inv.loc[inv["doc_type"] == "CREDIT", "amount"] < 0).all()
    assert (inv.loc[inv["doc_type"] == "INVOICE", "amount"] > 0).all()
    assert inv["amount_usd"].max() < 350_000


def test_oracle_vendor_match_and_payment_integrity(etl_res, kpi_res):
    om = kpi_res.oracle_match_summary
    assert om["raw_matched"] == 0
    assert om["padded_matched"] == 1152
    assert abs(om["padded_match_pct"] - (1152 / 1158)) < 1e-6

    valid_keys = set(zip(etl_res.fact_invoices["source_erp"], etl_res.fact_invoices["invoice_id"]))
    pay = etl_res.fact_payments
    orphans = sum((e, r) not in valid_keys for e, r in zip(pay["source_erp"], pay["invoice_ref"]))
    assert orphans == 0


def test_duplicate_detection_and_kpis(kpi_res):
    ds = kpi_res.duplicate_summary
    assert ds["duplicate_count"] == 18
    assert ds["already_paid_count"] == 3
    assert round(ds["total_exposure_usd"], 2) == 239219.68
    assert round(ds["already_paid_usd"], 2) == 43363.87

    hm = kpi_res.headline_metrics
    assert round(hm["vehicle_jun_pct"] * 100, 1) == 79.0
    assert round(hm["vehicle_total_pct"] * 100, 1) == 70.8
    assert round(hm["overall_total_pct"] * 100, 1) == 79.7


def test_pipeline_idempotent():
    r1 = run_etl()
    r2 = run_etl()
    pd.testing.assert_frame_equal(r1.fact_invoices, r2.fact_invoices)
    pd.testing.assert_frame_equal(r1.fact_payments, r2.fact_payments)


def test_workbook_structure_and_b2_purposes():
    wb_path = CODE_DIR.parent / "Case_A_Results.xlsx"
    assert wb_path.exists()
    wb = openpyxl.load_workbook(wb_path, data_only=True)
    expected_tabs = [
        "Submission",
        "On-Time Payment %",
        "On-Time Trend Chart",
        "Duplicate-Invoice Exposure",
        "Data Quality & Recon",
        "AI Declaration",
    ]
    assert wb.sheetnames == expected_tabs
    for tab in expected_tabs:
        b2_val = wb[tab]["B2"].value
        assert isinstance(b2_val, str) and len(b2_val.strip()) > 10, f"Missing B2 purpose on {tab}"
    assert wb["AI Declaration"]["D11"].value == "Yes"
