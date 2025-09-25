# merge_excel_preserve_two_rows.py
import pandas as pd
import glob
import os
import sys

# --- CONFIG: change this to your folder containing the Excel files ---
folder_path = "source"   # <- update this
pattern = os.path.join(folder_path, "*.xls*")  # match .xls and .xlsx files
# ---------------------------------------------------------------------

excel_files = sorted(glob.glob(pattern))
if not excel_files:
    print("No Excel files found in:", folder_path)
    sys.exit(1)

# 1) Read the first file RAW (header=None) so merged cells are preserved as one value + blanks
first_raw = pd.read_excel(excel_files[0], header=None)
header_rows = first_raw.iloc[:2].copy()  # keep first 2 rows exactly (title + labels)
data_first = first_raw.iloc[2:].copy()

# 2) Read other files as raw data, skipping first 2 rows
other_raws = []
for f in excel_files[1:]:
    raw = pd.read_excel(f, skiprows=2, header=None)
    other_raws.append(raw)

# 3) Determine maximum column count across all read pieces
max_cols = first_raw.shape[1]
for df in other_raws:
    if df.shape[1] > max_cols:
        max_cols = df.shape[1]

# helper to reindex columns to 0..max_cols-1 (pads with NaN if needed)
def reindex_cols(df, max_cols):
    return df.reindex(columns=range(max_cols))

# 4) Reindex all pieces to have the same number of columns
header_rows = reindex_cols(header_rows, max_cols)
data_first = reindex_cols(data_first, max_cols)
other_raws = [reindex_cols(df, max_cols) for df in other_raws]

# 5) Concatenate: keep header_rows only once at top, then all data rows
combined = pd.concat([header_rows, data_first] + other_raws, ignore_index=True)

# 6) Save to Excel WITHOUT pandas header (we already included header rows as data)
out_path = os.path.join(os.getcwd(), "merged.xlsx")
combined.to_excel(out_path, index=False, header=False)

print(f"✅ Merged {len(excel_files)} files into: {out_path}")
