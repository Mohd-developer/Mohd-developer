## 2024-05-18 - Openpyxl row iteration performance anti-pattern
**Learning:** In openpyxl, iterating through cells (e.g., `sheet.cell(row=i, column=1)`) to find the next empty row not only has an O(n) time complexity but also instantiates empty cell objects in memory for every checked cell that didn't previously exist, which can drastically increase memory overhead.
**Action:** Always use the built-in `sheet.max_row` property instead of manual while-loops when locating the boundaries of data in an openpyxl sheet to maintain O(1) performance and avoid unintended memory bloat.
