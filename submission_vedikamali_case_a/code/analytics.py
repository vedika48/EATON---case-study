"""Analytics module for Case A AP Payment Analysis.

Computes monthly On-Time Payment % KPIs (Jan-Jun 2026), entity/ERP breakdowns,
and Duplicate-Invoice Exposure metrics from the cleaned ETL tables.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

import pandas as pd

from etl import ETLResult

KPI_MONTHS = ["2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06"]


@dataclass
class AnalyticsResult:
    """Container for KPI tables, duplicate exposure tables, and key metrics."""

    kpi_segment_pct: pd.DataFrame
    kpi_segment_counts: pd.DataFrame
    kpi_entity_pct: pd.DataFrame
    kpi_erp_summary: pd.DataFrame
    duplicate_pairs: pd.DataFrame
    duplicate_summary: dict[str, Any]
    oracle_match_summary: dict[str, Any]
    headline_metrics: dict[str, Any]


def _pivot_ontime(df: pd.DataFrame, index_cols: list[str]) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Compute numeric on-time % pivot and 'X/Y' count pivot over KPI_MONTHS."""
    pct = df.pivot_table(
        index=index_cols, columns="due_month", values="is_on_time", aggfunc="mean"
    ).reindex(columns=KPI_MONTHS)
    tot = df.groupby(index_cols)["is_on_time"].mean()
    pct["Jan-Jun Total"] = tot

    cnt_on = df.pivot_table(
        index=index_cols, columns="due_month", values="is_on_time", aggfunc="sum"
    ).reindex(columns=KPI_MONTHS).fillna(0).astype(int)
    cnt_all = df.pivot_table(
        index=index_cols, columns="due_month", values="is_on_time", aggfunc="count"
    ).reindex(columns=KPI_MONTHS).fillna(0).astype(int)

    counts = pd.DataFrame(index=pct.index)
    for col in KPI_MONTHS:
        counts[col] = [
            f"{o}/{a}" if a > 0 else "0/0" for o, a in zip(cnt_on[col], cnt_all[col])
        ]
    tot_on = df.groupby(index_cols)["is_on_time"].sum().astype(int)
    tot_all = df.groupby(index_cols)["is_on_time"].count().astype(int)
    counts["Jan-Jun Total"] = [f"{o}/{a}" for o, a in zip(tot_on, tot_all)]
    return pct.reset_index(), counts.reset_index()


def compute_kpis(etl: ETLResult) -> AnalyticsResult:
    """Compute all required KPIs and duplicate-invoice exposure reports."""
    inv = etl.fact_invoices

    # Clean standard invoices due Jan-Jun 2026 (exclude credits & secondary duplicates)
    kpi_df = inv[
        (inv["doc_type"] == "INVOICE")
        & (~inv["is_dup_secondary"])
        & (inv["due_month"].isin(KPI_MONTHS))
    ].copy()

    seg_pct, seg_cnt = _pivot_ontime(kpi_df, ["segment"])

    # Append Overall Company and Overall (Excl. Vehicle) summary rows
    for label, subset in [
        ("Overall Company (All 5)", kpi_df),
        ("Overall (Excl. Vehicle)", kpi_df[kpi_df["segment"] != "Vehicle"]),
    ]:
        row_pct = {"segment": label}
        row_cnt = {"segment": label}
        for m in KPI_MONTHS:
            sub_m = subset[subset["due_month"] == m]
            row_pct[m] = float(sub_m["is_on_time"].mean()) if len(sub_m) else 0.0
            row_cnt[m] = f"{int(sub_m['is_on_time'].sum())}/{len(sub_m)}"
        row_pct["Jan-Jun Total"] = float(subset["is_on_time"].mean())
        row_cnt["Jan-Jun Total"] = f"{int(subset['is_on_time'].sum())}/{len(subset)}"
        seg_pct = pd.concat([seg_pct, pd.DataFrame([row_pct])], ignore_index=True)
        seg_cnt = pd.concat([seg_cnt, pd.DataFrame([row_cnt])], ignore_index=True)

    ent_pct, ent_cnt = _pivot_ontime(
        kpi_df, ["segment", "company_code", "source_erp", "currency"]
    )
    ent_pct = ent_pct.merge(
        ent_cnt[["company_code", "Jan-Jun Total"]].rename(
            columns={"Jan-Jun Total": "On-Time / Due"}
        ),
        on="company_code",
        how="left",
    )

    erp_summary = (
        kpi_df.groupby("source_erp", as_index=False)
        .agg(
            invoices_due=("invoice_id", "count"),
            on_time_invoices=("is_on_time", "sum"),
            on_time_pct=("is_on_time", "mean"),
        )
    )
    erp_summary["on_time_invoices"] = erp_summary["on_time_invoices"].astype(int)

    # Duplicate-invoice exposure (18 near-duplicate pairs)
    dups = inv[inv["is_dup_pair"]].sort_values(
        ["vendor_id_clean", "invoice_num_norm", "invoice_date", "invoice_id"]
    )
    pair_records = []
    for (_, _), grp in dups.groupby(["vendor_id_clean", "invoice_num_norm"]):
        grp = grp.sort_values(["invoice_date", "invoice_id"])
        orig = grp.iloc[0]
        dup = grp.iloc[1]
        orig_paid = bool(orig["is_paid_full"])
        dup_paid = bool(dup["is_paid_full"])
        if orig_paid and dup_paid:
            status = "DOUBLE-PAID (Both Paid)"
        elif orig_paid:
            status = "Original Paid / Dup Unpaid (Block)"
        elif dup_paid:
            status = "Dup Paid / Original Unpaid"
        else:
            status = "Neither Paid (Block Dup)"

        pair_records.append(
            {
                "segment": dup["segment"],
                "company_code": dup["company_code"],
                "source_erp": dup["source_erp"],
                "vendor_id": dup["vendor_id_clean"],
                "vendor_name": dup["vendor_name"],
                "orig_invoice_id": orig["invoice_id"],
                "orig_invoice_num": orig["invoice_num"],
                "orig_invoice_date": orig["invoice_date"].strftime("%Y-%m-%d"),
                "dup_invoice_id": dup["invoice_id"],
                "dup_invoice_num": dup["invoice_num"],
                "dup_invoice_date": dup["invoice_date"].strftime("%Y-%m-%d"),
                "due_date": dup["due_date"].strftime("%Y-%m-%d"),
                "currency": dup["currency"],
                "amount_local": float(dup["amount"]),
                "fx_rate": float(dup["avg_rate"]),
                "exposure_usd": float(dup["amount_usd"]),
                "orig_paid": orig_paid,
                "dup_paid": dup_paid,
                "both_paid": orig_paid and dup_paid,
                "payment_status": status,
            }
        )

    dup_pairs_df = (
        pd.DataFrame(pair_records)
        .sort_values(["both_paid", "exposure_usd"], ascending=[False, False])
        .reset_index(drop=True)
    )

    dup_summary = {
        "duplicate_count": int(len(dup_pairs_df)),
        "total_exposure_usd": float(dup_pairs_df["exposure_usd"].sum()),
        "already_paid_count": int(dup_pairs_df["both_paid"].sum()),
        "already_paid_usd": float(dup_pairs_df.loc[dup_pairs_df["both_paid"], "exposure_usd"].sum()),
        "preventable_usd": float(dup_pairs_df.loc[~dup_pairs_df["both_paid"], "exposure_usd"].sum()),
        "orig_only_paid_count": int((dup_pairs_df["orig_paid"] & ~dup_pairs_df["dup_paid"]).sum()),
        "neither_paid_count": int((~dup_pairs_df["orig_paid"] & ~dup_pairs_df["dup_paid"]).sum()),
        "by_erp": dup_pairs_df.groupby("source_erp", as_index=False).agg(
            count=("dup_invoice_id", "count"),
            exposure_usd=("exposure_usd", "sum"),
            double_paid=("both_paid", "sum"),
        ),
        "by_segment": dup_pairs_df.groupby("segment", as_index=False).agg(
            count=("dup_invoice_id", "count"),
            exposure_usd=("exposure_usd", "sum"),
            double_paid=("both_paid", "sum"),
        ),
    }

    # Oracle vendor match stats (raw vs padded)
    ora_all = inv[inv["source_erp"] == "ORACLE"]
    valid_vendors = set(etl.dim_vendor["vendor_id"])
    ora_raw_matched = int(ora_all["vendor_id_raw"].isin(valid_vendors).sum())
    ora_padded_matched = int(ora_all["vendor_id"].isin(valid_vendors).sum())
    oracle_match_summary = {
        "total_unique_oracle": int(len(ora_all)),
        "raw_matched": ora_raw_matched,
        "raw_match_pct": ora_raw_matched / len(ora_all),
        "padded_matched": ora_padded_matched,
        "padded_match_pct": ora_padded_matched / len(ora_all),
        "unmatched_oracle": int(len(ora_all) - ora_padded_matched),
    }

    veh_row = seg_pct[seg_pct["segment"] == "Vehicle"].iloc[0]
    overall_row = seg_pct[seg_pct["segment"] == "Overall Company (All 5)"].iloc[0]
    ex_veh_row = seg_pct[seg_pct["segment"] == "Overall (Excl. Vehicle)"].iloc[0]

    headline_metrics = {
        "vehicle_jun_pct": float(veh_row["2026-06"]),
        "vehicle_total_pct": float(veh_row["Jan-Jun Total"]),
        "overall_total_pct": float(overall_row["Jan-Jun Total"]),
        "ex_vehicle_total_pct": float(ex_veh_row["Jan-Jun Total"]),
        "oracle_total_pct": float(erp_summary.loc[erp_summary["source_erp"] == "ORACLE", "on_time_pct"].iloc[0]),
        "sap_total_pct": float(erp_summary.loc[erp_summary["source_erp"] == "SAP", "on_time_pct"].iloc[0]),
        "total_kpi_invoices": int(len(kpi_df)),
        "total_clean_usd": float(inv[~inv["is_dup_secondary"]]["amount_usd"].sum()),
    }

    return AnalyticsResult(
        kpi_segment_pct=seg_pct,
        kpi_segment_counts=seg_cnt,
        kpi_entity_pct=ent_pct,
        kpi_erp_summary=erp_summary,
        duplicate_pairs=dup_pairs_df,
        duplicate_summary=dup_summary,
        oracle_match_summary=oracle_match_summary,
        headline_metrics=headline_metrics,
    )
