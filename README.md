- 👋 Hi, I’m @Mohd-developer
- 👀 I’m interested in ...
- 🌱 I’m currently learning ...
- 💞️ I’m looking to collaborate on ...
- 📫 How to reach me ...

<!---
Mohd-developer/Mohd-developer is a ✨ special ✨ repository because its `README.md` (this file) appears on your GitHub profile.
You can click the Preview link to take a look at your changes.
--->

## Telegram to Excel Trading Journal Automation

This repository contains a Python script that automates logging your trades to an Excel file by reading messages sent to a Telegram bot.

### Features
* Connects Telegram to MS Excel to automate your trading journal.
* Extracts Stock Name, Broker (Dhan, Angel One, Kotak Neo), Lots, Buy Price, and Invested Amount from a Telegram message.
* Generates a pre-formatted Excel workbook (`trading_journal.xlsx`) with two sheets:
  * **Dashboard:** Displays Invested Funds, Current Portfolio Value, and Available Cash for your brokers.
  * **Trading Log:** Pre-formatted with 2000 columns to log individual trades. Includes conditional formatting (Green for profit, Red for loss).

### Requirements
* Python 3
* `openpyxl`
* `python-telegram-bot`

Install dependencies:
```bash
pip install openpyxl python-telegram-bot
```

### Setup and Usage
1. Obtain a Telegram Bot Token from [@BotFather](https://t.me/BotFather) on Telegram.
2. Export your token as an environment variable:
   ```bash
   export TELEGRAM_TOKEN="your_token_here"
   ```
3. Run the bot:
   ```bash
   python telegram_bot.py
   ```
4. Send a message to your Telegram bot in the following format:
   ```text
   Stock: AAPL
   Broker: Dhan
   Lots: 10
   Buy Price: 150
   Invested: 1500
   ```
   The bot will parse the message and add a new row to `trading_journal.xlsx`.
