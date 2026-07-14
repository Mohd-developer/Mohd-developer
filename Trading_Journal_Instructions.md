# Trading Journal Excel Sheet Instructions

This document provides instructions on the structure and usage of the `Trading_Journal.xlsx` file.

## 1. Structure and Layout

The Excel workbook consists of two sheets:
- **Dashboard**: Gives a summary of your portfolio and broker balances.
- **Trade Log**: Logs your individual trades, showing investments, current values, and profit/loss.

### Dashboard Sheet
The Dashboard is structured into two main sections:
1. **Portfolio Summary:**
    - **Total Invested Amount:** Sum of all your initial investments.
    - **Total Current Value:** Sum of the current value of all your holdings.
    - **Total Profit / Loss:** The net profit or loss across all trades.
2. **Broker Balances:**
    - A simple table to manually track your available funds across **Dhan**, **Angel One**, and **Kotak Neo**.
    - Calculates the total available funds across all brokers.

### Trade Log Sheet
This sheet contains the following columns for data entry:
- **Date**: Date of the trade.
- **Stock Name**: Name of the stock.
- **Broker Used**: A dropdown to select Dhan, Angel One, or Kotak Neo.
- **Quantity**: The number of shares bought.
- **Buy Price**: The price at which the stock was bought.
- **Total Invested Amount**: Automatically calculated (Quantity * Buy Price).
- **Current Price**: The current market price of the stock.
- **Current Value**: Automatically calculated (Quantity * Current Price).
- **Profit & Loss**: Automatically calculated (Current Value - Total Invested Amount).

---

## 2. Excel Formulas Used

The file has been pre-configured with the following formulas to automate calculations:

### In `Trade Log` Sheet
For row 2 (which can be dragged down for subsequent rows):
- **Total Invested Amount (Column F):** `=D2*E2`
  *(Quantity multiplied by Buy Price)*
- **Current Value (Column H):** `=D2*G2`
  *(Quantity multiplied by Current Price)*
- **Profit & Loss (Column I):** `=H2-F2`
  *(Current Value minus Total Invested Amount)*

### In `Dashboard` Sheet
- **Total Invested Amount (B2):** `=SUM('Trade Log'!F2:F1000)`
- **Total Current Value (B3):** `=SUM('Trade Log'!H2:H1000)`
- **Total Profit / Loss (B4):** `=SUM('Trade Log'!I2:I1000)`
- **Total Available Funds (B11):** `=SUM(B8:B10)`

---

## 3. How to Setup Color-Coded Conditional Formatting manually
*Note: The generated `Trading_Journal.xlsx` file already contains this conditional formatting, but here are the instructions on how it was applied in Excel.*

We want to highlight the **Profit & Loss** column (Column I in the Trade Log) such that:
- Profits (> 0) appear in **Green**.
- Losses (< 0) appear in **Red**.

**Step-by-step instructions:**
1. Open the `Trade Log` sheet.
2. Select the data range in the Profit & Loss column (e.g., `I2:I1000`).
3. On the **Home** tab, click **Conditional Formatting** > **Highlight Cells Rules** > **Greater Than...**
4. In the dialog box, enter `0`.
5. In the "with" dropdown, select **Custom Format...** (or choose "Green Fill with Dark Green Text"). If custom, set the Fill color to a light green and Font color to a dark green. Click **OK**.
6. While the range is still selected, click **Conditional Formatting** > **Highlight Cells Rules** > **Less Than...**
7. In the dialog box, enter `0`.
8. In the "with" dropdown, select **Custom Format...** (or choose "Light Red Fill with Dark Red Text"). If custom, set the Fill color to a light red and Font color to a dark red. Click **OK**.

Your Profit & Loss column will now automatically color-code based on whether it is positive or negative.
