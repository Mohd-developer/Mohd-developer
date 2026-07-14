import xlsxwriter

def create_trading_journal():
    # Create a new Excel file and add a worksheet.
    workbook = xlsxwriter.Workbook('Trading_Journal.xlsx')

    # Add sheets
    dashboard_sheet = workbook.add_worksheet('Dashboard')
    trade_log_sheet = workbook.add_worksheet('Trade Log')

    # Formats
    header_format = workbook.add_format({
        'bold': True,
        'bg_color': '#4F81BD',
        'font_color': 'white',
        'border': 1,
        'align': 'center',
        'valign': 'vcenter'
    })

    currency_format = workbook.add_format({'num_format': '₹#,##0.00'})
    bold_format = workbook.add_format({'bold': True})

    # ----------------- Dashboard Sheet -----------------
    dashboard_sheet.set_column('A:B', 20)

    # Portfolio Summary Section
    dashboard_sheet.write('A1', 'Portfolio Summary', header_format)
    dashboard_sheet.merge_range('A1:B1', 'Portfolio Summary', header_format)
    dashboard_sheet.write('A2', 'Total Invested Amount', bold_format)
    dashboard_sheet.write('B2', "='Trade Log'!E2", currency_format) # Will link to sum in Trade Log
    dashboard_sheet.write('A3', 'Total Current Value', bold_format)
    dashboard_sheet.write('B3', "='Trade Log'!G2", currency_format)
    dashboard_sheet.write('A4', 'Total Profit / Loss', bold_format)
    dashboard_sheet.write('B4', "='Trade Log'!H2", currency_format)

    # Broker Balances Section
    dashboard_sheet.write('A6', 'Broker Balances', header_format)
    dashboard_sheet.merge_range('A6:B6', 'Broker Balances', header_format)
    dashboard_sheet.write('A7', 'Broker', bold_format)
    dashboard_sheet.write('B7', 'Available Funds', bold_format)
    dashboard_sheet.write('A8', 'Dhan')
    dashboard_sheet.write('B8', 0, currency_format)
    dashboard_sheet.write('A9', 'Angel One')
    dashboard_sheet.write('B9', 0, currency_format)
    dashboard_sheet.write('A10', 'Kotak Neo')
    dashboard_sheet.write('B10', 0, currency_format)
    dashboard_sheet.write('A11', 'Total Available', bold_format)
    dashboard_sheet.write('B11', '=SUM(B8:B10)', currency_format)

    # ----------------- Trade Log Sheet -----------------
    columns = [
        'Date', 'Stock Name', 'Broker Used', 'Quantity', 'Buy Price',
        'Total Invested Amount', 'Current Price', 'Current Value', 'Profit & Loss'
    ]

    trade_log_sheet.set_column('A:I', 18)

    # Write headers
    for col_num, header in enumerate(columns):
        trade_log_sheet.write(0, col_num, header, header_format)

    # Formulas for sums (we'll place them at row 2 for overall sums, and start data at row 4)
    # But usually it's better to have data downwards. Let's just create a table.

    # We will write example data to show how it works
    # Row 1 (Index 1) will be an example row
    trade_log_sheet.write('A2', '2023-10-27')
    trade_log_sheet.write('B2', 'TATA MOTORS')
    trade_log_sheet.write('C2', 'Dhan')
    trade_log_sheet.write('D2', 10)
    trade_log_sheet.write('E2', 600, currency_format)

    # Total Invested = Quantity * Buy Price
    trade_log_sheet.write_formula('F2', '=D2*E2', currency_format)

    trade_log_sheet.write('G2', 650, currency_format)

    # Current Value = Quantity * Current Price
    trade_log_sheet.write_formula('H2', '=D2*G2', currency_format)

    # Profit & Loss = Current Value - Total Invested
    trade_log_sheet.write_formula('I2', '=H2-F2', currency_format)

    # Conditional formatting for Profit & Loss (Column I)
    green_format = workbook.add_format({'bg_color': '#C6EFCE', 'font_color': '#006100'})
    red_format = workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})

    # Apply to a large range assuming many trades
    trade_log_sheet.conditional_format('I2:I1000', {'type': 'cell',
                                                    'criteria': '>',
                                                    'value': 0,
                                                    'format': green_format})

    trade_log_sheet.conditional_format('I2:I1000', {'type': 'cell',
                                                    'criteria': '<',
                                                    'value': 0,
                                                    'format': red_format})

    # Correct dashboard sums
    # Instead of pointing to single cell, point to sum of columns
    dashboard_sheet.write_formula('B2', '=SUM(\'Trade Log\'!F2:F1000)', currency_format)
    dashboard_sheet.write_formula('B3', '=SUM(\'Trade Log\'!H2:H1000)', currency_format)
    dashboard_sheet.write_formula('B4', '=SUM(\'Trade Log\'!I2:I1000)', currency_format)

    # Add data validation for broker
    trade_log_sheet.data_validation('C2:C1000', {'validate': 'list',
                                                 'source': ['Dhan', 'Angel One', 'Kotak Neo']})

    workbook.close()
    print("Trading_Journal.xlsx generated successfully.")

if __name__ == "__main__":
    create_trading_journal()
