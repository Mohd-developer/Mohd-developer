## 2026-07-21 - [O(N) to O(1) empty row detection in openpyxl]
**Learning:** Iterating row by row (`while sheet.cell(row=next_row, column=1).value is not None`) to find the next empty row is an O(N) operation and causes unnecessary overhead in `openpyxl`. As the Excel sheet grows, this becomes a performance bottleneck for logging trades.
**Action:** Always use `sheet.max_row` combined with direct row calculation to find empty rows in `openpyxl`, reducing the operation to O(1).
