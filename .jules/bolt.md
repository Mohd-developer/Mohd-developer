## 2024-06-25 - Openpyxl row finding optimization
**Learning:** O(n) row finding with `while sheet.cell(row=next_row, column=1).value is not None:` loops is a significant performance bottleneck in `openpyxl`, becoming drastically slower as datasets scale compared to using O(1) properties like `sheet.max_row` and `sheet.append()`.
**Action:** Always prefer `sheet.append()` for insertion and `sheet.max_row` to query the highest index rather than iterative row scanning to ensure time complexity stays at O(1).
