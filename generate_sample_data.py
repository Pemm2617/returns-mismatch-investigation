import pandas as pd
import numpy as np
import os

np.random.seed(42)

os.makedirs("sample_input_files", exist_ok=True)

# ── Constituent File ──────────────────────────────────────────────────────────
n = 25
start_prices = np.round(np.random.uniform(100, 5000, n), 2)
end_prices   = np.round(start_prices * (1 + np.random.uniform(-0.03, 0.03, n)), 2)
weights      = np.round(np.random.dirichlet(np.ones(n)) * 100, 6)

constituent_df = pd.DataFrame({
    "Security_ID":          [f"SEC{str(i).zfill(4)}" for i in range(1, n+1)],
    "Security_Name":        [f"Company {i} Ltd" for i in range(1, n+1)],
    "ISIN":                 [f"IN{str(i).zfill(10)}" for i in range(1, n+1)],
    "Weight":               weights,
    "Start_Price":          start_prices,
    "End_Price":            end_prices,
    "Constituent_Return":   np.round((end_prices - start_prices) / start_prices * 100, 6),
    "Sector":               np.random.choice(["Technology","Finance","Energy","Healthcare","Consumer"], n),
    "Country":              np.random.choice(["India","Japan","Australia","Singapore"], n),
})
constituent_df.to_csv("sample_input_files/APAC_TECH_INDEX_Constituents_20250101.csv", index=False)

# ── Index Level File ──────────────────────────────────────────────────────────
# Index return = weighted average of constituent returns (with tiny rounding difference to simulate real scenario)
index_return = np.round(np.sum(weights * constituent_df["Constituent_Return"]) / 100, 6)

index_df = pd.DataFrame({
    "Index_Name":   ["APAC_TECH_INDEX"],
    "Date":         ["2025-01-01"],
    "Open_Value":   [np.round(np.random.uniform(1000, 5000), 2)],
    "Close_Value":  [np.round(np.random.uniform(1000, 5000), 2)],
    "Index_Return": [index_return],
    "Currency":     ["USD"],
})
index_df.to_csv("sample_input_files/APAC_TECH_INDEX_Levels_20250101.csv", index=False)

print("Sample files generated.")
print(f"Constituents : {len(constituent_df)} securities")
print(f"Index Return : {index_return}%")
