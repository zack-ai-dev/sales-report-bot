# 📊 Daily Sales Report Automation Bot

A Python automation tool that converts raw order CSV files into a 
professional multi-sheet Excel report with charts, then emails it 
automatically to the manager.

## ✨ Features

- Validates and cleans order data (handles missing/invalid rows)
- Excludes cancelled/refunded orders automatically
- Generates a multi-sheet Excel report:
  - **Summary**: total sales, orders, average order value
  - **Top Products**: top 5 by revenue
  - **Daily Trend**: sales per day
- Embeds a bar chart inside Excel + creates a standalone PNG trend chart
- Sends email with Excel + PNG attachments via Gmail SMTP
- Logs errors to `error.log`
- `--dry-run` flag for testing without sending email

## 🚀 Quick Start

```bash
pip install -r requirements.txt

Test without sending email

python main.py --dry-run
Input Format;
orders.csv must contain these columns:

Column	Type	Example
order_id	int/str	1001
date	YYYY-MM-DD	2026-12-10
product_name	str	Laptop
quantity	int	2
unit_price	float	500.00
customer_email	str	user@example.com
status	str	completed
 Gmail App Password Setup
Enable 2-Factor Authentication on your Google account

Go to https://myaccount.google.com/apppasswords

Generate a 16-character app password

Export it: export GMAIL_APP_PASSWORD="xxxx xxxx xxxx xxxx"

🛠 Tech Stack
Python 3.10+, pandas, openpyxl, matplotlib, PyYAML

📝 Notes
Average Order Value = Total Sales / Unique Order IDs.
If your CSV has multiple rows per order, this reflects the average
per order, not per line item.

Cancelled/refunded orders are excluded by default (configurable in
config.yaml).

cp config.example.yaml config.yaml   # then edit it
export GMAIL_APP_PASSWORD="your_16_char_app_password"
python main.py --input orders.csv --output output
