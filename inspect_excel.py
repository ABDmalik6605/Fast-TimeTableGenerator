import sys
import pandas as pd

path = sys.argv[1] if len(sys.argv) > 1 else 'FSC Timetable Fall 2025 v1.3-Consolidated.xlsx'

xl = pd.ExcelFile(path, engine='openpyxl')
sheet = xl.sheet_names[0]
df = xl.parse(sheet, header=None)

rows, cols = df.shape
print(f"Sheet: {sheet}  Shape: {rows} x {cols}")

# Print a compact view of the top-left 35x25 cells
rmax, cmax = min(40, rows), min(30, cols)
for r in range(rmax):
    row_vals = []
    for c in range(cmax):
        val = df.iat[r, c]
        if pd.isna(val):
            row_vals.append("")
        else:
            s = str(val)
            s = s.replace('\n', ' ').strip()
            if len(s) > 28:
                s = s[:25] + '…'
            row_vals.append(s)
    print(f"R{r:02d} | " + " | ".join(row_vals))


