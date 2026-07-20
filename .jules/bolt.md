## 2024-06-25 - O(1) Row Finding in openpyxl
**Learning:** Finding the next empty row by iterating with a while loop takes O(N) time and scales poorly as the spreadsheet grows. Openpyxl provides `sheet.max_row` which correctly yields the maximum row in O(1) time.
**Action:** When using openpyxl, always use `sheet.max_row + 1` instead of iterating to find the next available row to improve performance and avoid N+1 bottlenecks.
