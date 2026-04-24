Excel Data Cleaning & Analysis Tool:
  A desktop GUI application built with Python to load, clean, analyze, and visualize Excel/CSV data.

Requirements:
- pip install pandas numpy matplotlib openpyxl

Run:

```
python excel_tool.py
```

Features:

- Load Data ( `.xlsx`, `.xls`, `.csv` )
- Clean, remove duplicates, handle missing values (mean/median/mode/drop)
- Analyze, stats summary, group-by aggregation, column types 
- Filter; Contains, `==`, `!=`, `>`, `<` and more
- Visualize; Histogram, bar, scatter, boxplot, correlation heatmap
- Export; Save cleaned data as Excel/CSV, save report as TXT 
- Auto-detect; Flags missing values, duplicates, and outliers (IQR)

Notes:

- Preview is capped at 500 rows for performance; full data is processed in memory.
- Use **Reset Data** to undo all cleaning steps and restore the original file.
