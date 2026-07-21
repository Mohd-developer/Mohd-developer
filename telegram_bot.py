import os
import re
import datetime
import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.formatting.rule import CellIsRule
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, filters, ContextTypes

EXCEL_FILE = "trading_journal.xlsx"

def setup_excel():
    if os.path.exists(EXCEL_FILE):
        return

    wb = openpyxl.Workbook()

    # 1. Trading Log Sheet
    log_sheet = wb.active
    log_sheet.title = "Trading Log"

    headers = [
        "Date", "Time", "Stock Name", "Broker", "Lots",
        "Buy Price", "Total Invested Amount", "Sell Price",
        "Current Value", "Profit/Loss"
    ]

    log_sheet.append(headers)

    # Apply Conditional Formatting for Profit/Loss (Column J)
    green_fill = PatternFill(start_color='00FF00', end_color='00FF00', fill_type='solid')
    red_fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')

    log_sheet.conditional_formatting.add('J2:J2000',
        CellIsRule(operator='greaterThan', formula=['0'], stopIfTrue=True, fill=green_fill))
    log_sheet.conditional_formatting.add('J2:J2000',
        CellIsRule(operator='lessThan', formula=['0'], stopIfTrue=True, fill=red_fill))

    # Adjust column widths
    for col in range(1, 11):
        log_sheet.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 20

    # 2. Dashboard Sheet
    dashboard = wb.create_sheet(title="Dashboard")

    dash_headers = ["Broker", "Invested Funds", "Current Portfolio Value", "Available Cash"]
    dashboard.append(dash_headers)

    brokers = ["Dhan", "Angel One", "Kotak Neo"]
    for i, broker in enumerate(brokers, start=2):
        dashboard.cell(row=i, column=1, value=broker)
        # Sum of 'Total Invested Amount' (Col G) for each broker
        dashboard.cell(row=i, column=2, value=f'=SUMIFS(\'Trading Log\'!G2:G2000, \'Trading Log\'!D2:D2000, "{broker}")')
        # Sum of 'Current Value' (Col I) for each broker
        dashboard.cell(row=i, column=3, value=f'=SUMIFS(\'Trading Log\'!I2:I2000, \'Trading Log\'!D2:D2000, "{broker}")')
        # Available Cash (User can manually enter this, defaulting to 0)
        dashboard.cell(row=i, column=4, value=0)

    # Adjust column widths
    for col in range(1, 5):
        dashboard.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 25

    wb.save(EXCEL_FILE)


def parse_trade_message(text):
    data = {
        "stock": None,
        "broker": None,
        "lots": None,
        "buy_price": None,
        "invested": None
    }

    lines = text.split('\n')
    for line in lines:
        line_lower = line.lower()
        if 'stock' in line_lower:
            data['stock'] = line.split(':')[-1].strip()
        elif 'broker' in line_lower:
            data['broker'] = line.split(':')[-1].strip()
        elif 'lots' in line_lower or 'qty' in line_lower:
            try:
                data['lots'] = float(re.findall(r"[-+]?\d*\.\d+|\d+", line)[0])
            except IndexError:
                pass
        elif 'buy price' in line_lower or 'price' in line_lower:
            try:
                data['buy_price'] = float(re.findall(r"[-+]?\d*\.\d+|\d+", line)[0])
            except IndexError:
                pass
        elif 'invested' in line_lower or 'amount' in line_lower or 'total' in line_lower:
            try:
                data['invested'] = float(re.findall(r"[-+]?\d*\.\d+|\d+", line)[0])
            except IndexError:
                pass

    return data

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    welcome_msg = (
        "Welcome to your Trading Journal Bot!\n\n"
        "Send your trade details in the following format:\n"
        "Stock: <Name>\n"
        "Broker: <Dhan / Angel One / Kotak Neo>\n"
        "Lots: <Number>\n"
        "Buy Price: <Price>\n"
        "Invested: <Total Amount>"
    )
    await update.message.reply_text(welcome_msg)

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text
    trade_data = parse_trade_message(text)

    if not all([trade_data['stock'], trade_data['broker']]):
        await update.message.reply_text("Could not parse the trade details fully. Please ensure Stock and Broker are provided.")
        return

    try:
        setup_excel()
        wb = openpyxl.load_workbook(EXCEL_FILE)
        sheet = wb["Trading Log"]

        # Find next empty row
        # ⚡ Bolt: Replaced O(N) while loop with O(1) max_row lookup.
        # This significantly speeds up row insertion as the trading journal grows.
        next_row = sheet.max_row + 1

        now = datetime.datetime.now()

        # Headers: Date, Time, Stock Name, Broker, Lots, Buy Price, Total Invested Amount, Sell Price, Current Value, Profit/Loss
        sheet.cell(row=next_row, column=1, value=now.strftime("%Y-%m-%d"))
        sheet.cell(row=next_row, column=2, value=now.strftime("%H:%M:%S"))
        sheet.cell(row=next_row, column=3, value=trade_data['stock'])
        sheet.cell(row=next_row, column=4, value=trade_data['broker'])
        sheet.cell(row=next_row, column=5, value=trade_data['lots'] if trade_data['lots'] else 0)
        sheet.cell(row=next_row, column=6, value=trade_data['buy_price'] if trade_data['buy_price'] else 0)
        sheet.cell(row=next_row, column=7, value=trade_data['invested'] if trade_data['invested'] else 0)

        # Default Sell Price and Current Value to empty for now
        # Current Value can default to invested if it's an open position
        sheet.cell(row=next_row, column=9, value=trade_data['invested'] if trade_data['invested'] else 0)

        # Profit/Loss formula = Current Value (I) - Total Invested (G)
        sheet.cell(row=next_row, column=10, value=f"=I{next_row}-G{next_row}")

        wb.save(EXCEL_FILE)

        await update.message.reply_text(f"Trade logged successfully for {trade_data['stock']} on {trade_data['broker']}!")

    except Exception as e:
        await update.message.reply_text(f"An error occurred while logging the trade: {str(e)}")

def main():
    token = os.environ.get("TELEGRAM_TOKEN")
    if not token:
        print("Error: TELEGRAM_TOKEN environment variable not set.")
        return

    setup_excel()
    application = ApplicationBuilder().token(token).build()

    application.add_handler(CommandHandler("start", start))
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))

    print("Bot is running...")
    application.run_polling()

if __name__ == '__main__':
    main()
