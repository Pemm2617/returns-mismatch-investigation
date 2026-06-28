"""
=============================================================================
Automation 2: Return Mismatch Investigation Tool
=============================================================================
Author      : Prem Channapattan
Description : Automates the investigation of return discrepancies between
              constituent-level returns and index-level returns reported
              in client files.

              Previously this process required manually downloading files,
              performing calculations in Excel using VLOOKUP and formulas,
              and raising JIRA tickets to internal teams — taking 2 to 3
              hours per investigation.

              This script:
              1. Retrieves constituent and index files via API (simulated)
              2. Calculates weighted average constituent returns
              3. Compares with reported index return
              4. Flags discrepancies beyond an acceptable threshold
              5. Generates a detailed output Excel report

              Result: Investigation time reduced from 2-3 hours to
                      under 10-15 seconds.

NOTE: This is a demonstration script using dummy data.
      Actual implementation retrieves files from internal APIs.
      All company-specific endpoints and credentials have been
      replaced with simulated functions.
=============================================================================
"""

import pandas as pd
import numpy as np
import os
import logging
from datetime import datetime

# ── Logging Setup ─────────────────────────────────────────────────────────────
logging.basicConfig(
    filename="returns_mismatch.log",
    level=logging.INFO,
    format="%(asctime)s — %(levelname)s — %(message)s"
)

# ── Configuration ─────────────────────────────────────────────────────────────
THRESHOLD       = 0.0001    # Acceptable return difference (0.01%)
OUTPUT_FOLDER   = "output_reports"
os.makedirs(OUTPUT_FOLDER, exist_ok=True)


# ── Step 1: Retrieve Files via API (Simulated) ────────────────────────────────
def fetch_files_from_api(index_name, date):
    """
    In production this function calls internal APIs to retrieve
    constituent and index level files for a given index and date.
    Here it reads from local sample files to demonstrate the logic.
    """
    print(f"\n[Step 1] Fetching files for Index: {index_name} | Date: {date}")

    constituent_path = f"sample_input_files/{index_name}_Constituents_{date}.csv"
    index_path       = f"sample_input_files/{index_name}_Levels_{date}.csv"

    if not os.path.exists(constituent_path) or not os.path.exists(index_path):
        raise FileNotFoundError(
            f"Files not found for {index_name} on {date}. "
            f"Run generate_sample_data.py first."
        )

    constituent_df = pd.read_csv(constituent_path)
    index_df       = pd.read_csv(index_path)

    print(f"  Constituent file : {len(constituent_df)} securities loaded")
    print(f"  Index level file : {len(index_df)} record(s) loaded")
    logging.info(f"Files fetched for {index_name} on {date}")

    return constituent_df, index_df


# ── Step 2: Calculate Weighted Constituent Return ─────────────────────────────
def calculate_constituent_return(constituent_df):
    """
    Calculates the weighted average return of all constituents.
    Formula: Sum of (Weight% * Constituent_Return) / 100
    This replicates how index returns are derived from constituent data.
    """
    print(f"\n[Step 2] Calculating weighted constituent returns...")

    # Validate required columns
    required = ["Security_ID", "Weight", "Constituent_Return"]
    missing  = [c for c in required if c not in constituent_df.columns]
    if missing:
        raise ValueError(f"Missing columns in constituent file: {missing}")

    constituent_df["Weighted_Return"] = (
        constituent_df["Weight"] * constituent_df["Constituent_Return"] / 100
    )

    total_weighted_return = round(constituent_df["Weighted_Return"].sum(), 6)

    print(f"  Total securities        : {len(constituent_df)}")
    print(f"  Total weight            : {constituent_df['Weight'].sum():.4f}%")
    print(f"  Calculated Index Return : {total_weighted_return:.6f}%")
    logging.info(f"Calculated constituent return: {total_weighted_return}")

    return constituent_df, total_weighted_return


# ── Step 3: Compare with Index Level Return ───────────────────────────────────
def compare_returns(calculated_return, index_df):
    """
    Compares the calculated constituent return against the
    reported index level return and identifies any discrepancy.
    """
    print(f"\n[Step 3] Comparing with index level return...")

    reported_return = index_df["Index_Return"].iloc[0]
    difference      = round(abs(calculated_return - reported_return), 8)
    mismatch_found  = difference > THRESHOLD

    print(f"  Reported Index Return   : {reported_return:.6f}%")
    print(f"  Calculated Return       : {calculated_return:.6f}%")
    print(f"  Difference              : {difference:.8f}%")
    print(f"  Threshold               : {THRESHOLD}%")
    print(f"  Mismatch Found          : {'YES — Escalate to internal team' if mismatch_found else 'NO — Clear to send to client'}")

    logging.info(
        f"Reported: {reported_return} | Calculated: {calculated_return} | "
        f"Difference: {difference} | Mismatch: {mismatch_found}"
    )

    return reported_return, difference, mismatch_found


# ── Step 4: Generate Output Report ───────────────────────────────────────────
def generate_output_report(index_name, date, constituent_df,
                            index_df, calculated_return,
                            reported_return, difference, mismatch_found):
    """
    Generates a detailed Excel output report with:
    - Summary sheet showing investigation result
    - Constituent detail sheet with individual returns
    - Index level sheet for reference
    """
    print(f"\n[Step 4] Generating output report...")

    output_path = os.path.join(
        OUTPUT_FOLDER,
        f"{index_name}_ReturnsMismatch_{date}_Report.xlsx"
    )

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:

        # --- Sheet 1: Investigation Summary ---
        summary = pd.DataFrame({
            "Field": [
                "Index Name",
                "Investigation Date",
                "Report Generated",
                "Total Constituents",
                "Reported Index Return (%)",
                "Calculated Constituent Return (%)",
                "Difference (%)",
                "Threshold (%)",
                "Mismatch Found",
                "Recommended Action",
            ],
            "Value": [
                index_name,
                date,
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                len(constituent_df),
                f"{reported_return:.6f}",
                f"{calculated_return:.6f}",
                f"{difference:.8f}",
                f"{THRESHOLD}",
                "YES" if mismatch_found else "NO",
                "Escalate to internal team for review"
                if mismatch_found
                else "No discrepancy found — clear to communicate to client",
            ]
        })
        summary.to_excel(writer, sheet_name="Investigation Summary", index=False)

        # --- Sheet 2: Constituent Detail ---
        constituent_df.to_excel(writer, sheet_name="Constituent Detail", index=False)

        # --- Sheet 3: Index Level Reference ---
        index_df.to_excel(writer, sheet_name="Index Level Reference", index=False)

    print(f"  Output report saved: {output_path}")
    logging.info(f"Output report generated: {output_path}")

    return output_path


# ── Main Investigation Pipeline ───────────────────────────────────────────────
def run_investigation(index_name, date):
    """
    Master function that runs the complete returns mismatch
    investigation for a given index and date.
    """
    print(f"\n{'='*60}")
    print(f"  Return Mismatch Investigation Tool")
    print(f"  Index : {index_name}")
    print(f"  Date  : {date}")
    print(f"  Start : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"{'='*60}")

    start_time = datetime.now()

    # Step 1 — Fetch files
    constituent_df, index_df = fetch_files_from_api(index_name, date)

    # Step 2 — Calculate returns
    constituent_df, calculated_return = calculate_constituent_return(constituent_df)

    # Step 3 — Compare returns
    reported_return, difference, mismatch_found = compare_returns(
        calculated_return, index_df
    )

    # Step 4 — Generate report
    output_path = generate_output_report(
        index_name, date, constituent_df, index_df,
        calculated_return, reported_return, difference, mismatch_found
    )

    end_time  = datetime.now()
    elapsed   = (end_time - start_time).total_seconds()

    print(f"\n{'='*60}")
    print(f"  INVESTIGATION COMPLETE")
    print(f"  Time taken    : {elapsed:.2f} seconds")
    print(f"  Output report : {output_path}")
    print(f"  Result        : {'MISMATCH FOUND — Escalate' if mismatch_found else 'NO MISMATCH — Clear to send to client'}")
    print(f"{'='*60}\n")


# ── Entry Point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    # Generate sample data first
    print("Generating sample input files...")
    exec(open("generate_sample_data.py").read())

    # Run investigation
    run_investigation(
        index_name = "APAC_TECH_INDEX",
        date       = "20250101"
    )
