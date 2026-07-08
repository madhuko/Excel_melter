"""
run.py -- run this directly, no arguments needed:

    python3 run.py

Just edit the two variables below (EXCEL_FILE, CONFIG_FILE) to point at
whatever you're working on. It reads the excel file, melts it according
to the config, prints a preview, and saves the full result as a CSV.
"""

from excel_melter import melt_from_yaml

# ---- EDIT THESE TWO LINES FOR YOUR OWN FILE -------------------------------
EXCEL_FILE = "bpm6_full.xlsx"
CONFIG_FILE = "Config_BPM6_full.yaml"
OUTPUT_CSV = "ram.csv"
# ----------------------------------------------------------------------------

if __name__ == "__main__":
    df = melt_from_yaml(EXCEL_FILE, CONFIG_FILE)

    print(f"Melted {len(df)} rows.\n")
    print(df.head(10).to_string(index=False))
    if len(df) > 10:
        print(f"... ({len(df) - 10} more rows)")

    df.to_csv(OUTPUT_CSV, index=False)
    print(f"\nSaved full result to {OUTPUT_CSV}")
