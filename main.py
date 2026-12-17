import os
import sys
import ssl
import smtplib
import logging
import argparse

from pathlib import Path
from datetime import datetime
from email.message import EmailMessage

import pandas as pd
import yaml
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter


# ==========================================
# CONFIGURATION
# ==========================================

BASE_DIR = Path(__file__).resolve().parent

LOG_FILE = BASE_DIR / "error.log"

REQUIRED_COLUMNS = [
    "order_id",
    "date",
    "product_name",
    "quantity",
    "unit_price",
    "customer_email",
    "status"
]

CURRENCY_FORMAT = '#,##0.00'


# ==========================================
# 1. LOGGING
# ==========================================

def setup_logging():

    logging.basicConfig(
        filename=LOG_FILE,
        level=logging.ERROR,
        format="%(asctime)s | %(levelname)s | %(message)s",
        encoding="utf-8"
    )


# ==========================================
# 2. LOAD CONFIGURATION
# ==========================================

def load_config():

    config_path = BASE_DIR / "config.yaml"

    if not config_path.exists():
        raise FileNotFoundError(
            "config.yaml does not exist"
        )

    with open(config_path, "r", encoding="utf-8") as file:

        config = yaml.safe_load(file) or {}

    if not config.get("shop_name"):
        raise ValueError("shop_name is required")

    config.setdefault("smtp_server", "smtp.gmail.com")
    config.setdefault("smtp_port", 465)

    config.setdefault(
        "password_env_var",
        "GMAIL_APP_PASSWORD"
    )

    config.setdefault(
        "excluded_statuses",
        ["cancelled", "canceled", "refunded"]
    )

    return config


# ==========================================
# 3. VALIDATE AND LOAD CSV
# ==========================================

def load_orders(csv_path, excluded_statuses):

    if not csv_path.exists():

        raise FileNotFoundError(
            f"CSV file not found: {csv_path}"
        )

    df = pd.read_csv(csv_path)

    if df.empty:

        raise ValueError(
            "CSV file contains no data"
        )

    df.columns = (
        df.columns.astype(str)
        .str.strip()
        .str.lower()
    )

    missing = set(REQUIRED_COLUMNS) - set(df.columns)

    if missing:

        raise ValueError(
            "Missing columns: "
            + ", ".join(sorted(missing))
        )

    # Convert data types

    df["date"] = pd.to_datetime(
        df["date"],
        errors="coerce"
    )

    df["quantity"] = pd.to_numeric(
        df["quantity"],
        errors="coerce"
    )

    df["unit_price"] = pd.to_numeric(
        df["unit_price"],
        errors="coerce"
    )

    df["product_name"] = (
        df["product_name"]
        .astype("string")
        .str.strip()
    )

    df["status"] = (
        df["status"]
        .astype("string")
        .str.strip()
        .str.lower()
    )

    # Detect invalid rows

    invalid = (
        df["date"].isna()
        | df["quantity"].isna()
        | df["unit_price"].isna()
        | df["product_name"].isna()
        | (df["product_name"] == "")
        | df["order_id"].isna()
        | (df["quantity"] <= 0)
        | (df["unit_price"] < 0)
    )

    invalid_count = int(invalid.sum())

    if invalid_count:

        logging.error(
            "Removed %s invalid rows",
            invalid_count
        )

        df = df.loc[~invalid].copy()

    if df.empty:

        raise ValueError(
            "No valid orders remain after validation"
        )

    # Remove cancelled and refunded orders

    excluded = {
        str(status).strip().lower()
        for status in excluded_statuses
    }

    before = len(df)

    df = df.loc[
        ~df["status"].isin(excluded)
    ].copy()

    if before > len(df):

        logging.error(
            "Removed %s excluded-status orders",
            before - len(df)
        )

    if df.empty:

        raise ValueError(
            "No reportable orders remain"
        )

    # Calculate revenue

    df["revenue"] = (
        df["quantity"] * df["unit_price"]
    )

    # Normalize dates

    df["date_only"] = df["date"].dt.normalize()

    if df["date_only"].isna().all():

        raise ValueError(
            "All dates are invalid"
        )

    return df


# ==========================================
# 4. CREATE MATPLOTLIB CHART
# ==========================================

def create_chart(daily, chart_path):

    if daily.empty:

        raise ValueError(
            "Cannot create chart from empty data"
        )

    # Safely convert dates

    daily = daily.copy()

    daily["date"] = pd.to_datetime(
        daily["date"],
        errors="coerce"
    )

    if daily["date"].isna().any():

        raise ValueError(
            "Invalid dates in daily trend"
        )

    # Create figure

    fig, ax = plt.subplots(
        figsize=(10, 5)
    )

    try:

        ax.plot(
            daily["date"],
            daily["daily_sales"],
            marker="o",
            linewidth=2
        )

        ax.set_title(
            "Daily Sales Trend"
        )

        ax.set_xlabel("Date")

        ax.set_ylabel("Sales Revenue")

        plt.setp(
            ax.get_xticklabels(),
            rotation=45
        )

        ax.grid(
            True,
            alpha=0.3
        )

        fig.tight_layout()

        fig.savefig(
            chart_path,
            dpi=150
        )

    finally:

        # Always release matplotlib resources

        plt.close(fig)


# ==========================================
# 5. CREATE EXCEL REPORT
# ==========================================

def create_excel_report(df, shop_name, output_dir):

    output_dir.mkdir(
        parents=True,
        exist_ok=True
    )

    today = datetime.now().strftime(
        "%Y-%m-%d"
    )

    excel_path = (
        output_dir / f"report_{today}.xlsx"
    )

    chart_path = (
        output_dir / f"daily_sales_{today}.png"
    )

    # Calculate statistics

    total_sales = float(
        df["revenue"].sum()
    )

    total_orders = int(
        df["order_id"].nunique()
    )

    average_order = (
        total_sales / total_orders
        if total_orders else 0
    )

    # SUMMARY

    summary = pd.DataFrame(
        [
            ["Shop Name", shop_name],
            ["Report Date", today],
            ["Total Sales", total_sales],
            ["Number of Orders", total_orders],
            ["Average Order Value", average_order],
            ["Total Units Sold", int(df["quantity"].sum())]
        ],
        columns=["Metric", "Value"]
    )

    # TOP PRODUCTS

    top_products = (
        df.groupby("product_name")
        .agg(
            quantity_sold=("quantity", "sum"),
            revenue=("revenue", "sum")
        )
        .reset_index()
        .sort_values(
            ["revenue", "quantity_sold"],
            ascending=False
        )
        .head(5)
    )

    # DAILY TREND

    daily = (
        df.groupby("date_only")
        .agg(
            daily_sales=("revenue", "sum")
        )
        .reset_index()
        .sort_values("date_only")
    )

    daily["date"] = pd.to_datetime(
        daily["date_only"],
        errors="coerce"
    )

    if daily["date"].isna().any():

        raise ValueError(
            "Invalid dates in daily trend"
        )

    daily = daily[
        ["date", "daily_sales"]
    ]

    # Write Excel sheets

    with pd.ExcelWriter(
        excel_path,
        engine="openpyxl"
    ) as writer:

        summary.to_excel(
            writer,
            sheet_name="Summary",
            index=False
        )

        top_products.to_excel(
            writer,
            sheet_name="Top Products",
            index=False
        )

        daily.to_excel(
            writer,
            sheet_name="Daily Trend",
            index=False
        )

    # ======================================
    # FORMAT EXCEL
    # ======================================

    wb = load_workbook(excel_path)

    header_fill = PatternFill(
        "solid",
        fgColor="1F4E78"
    )

    header_font = Font(
        color="FFFFFF",
        bold=True
    )

    for ws in wb.worksheets:

        ws.freeze_panes = "A2"

        ws.auto_filter.ref = ws.dimensions

        # Header formatting

        for cell in ws[1]:

            cell.fill = header_fill
            cell.font = header_font

            cell.alignment = Alignment(
                horizontal="center"
            )

        # Automatic column widths

        for column in ws.columns:

            max_length = max(
                len(str(cell.value))
                if cell.value is not None else 0
                for cell in column
            )

            letter = get_column_letter(
                column[0].column
            )

            ws.column_dimensions[
                letter
            ].width = min(
                max(max_length + 3, 14),
                35
            )

    # Summary currency formatting

    ws_summary = wb["Summary"]

    currency_metrics = {
        "Total Sales",
        "Average Order Value"
    }

    for row in range(
        2,
        ws_summary.max_row + 1
    ):

        metric = ws_summary.cell(
            row=row,
            column=1
        ).value

        if metric in currency_metrics:

            ws_summary.cell(
                row=row,
                column=2
            ).number_format = CURRENCY_FORMAT

    # Top products formatting

    ws_products = wb["Top Products"]

    for row in range(
        2,
        ws_products.max_row + 1
    ):

        ws_products.cell(
            row=row,
            column=3
        ).number_format = CURRENCY_FORMAT

    # Daily trend formatting

    ws_daily = wb["Daily Trend"]

    for row in range(
        2,
        ws_daily.max_row + 1
    ):

        ws_daily.cell(
            row=row,
            column=1
        ).number_format = "yyyy-mm-dd"

        ws_daily.cell(
            row=row,
            column=2
        ).number_format = CURRENCY_FORMAT

    # ======================================
    # EXCEL BAR CHART
    # ======================================

    if ws_daily.max_row >= 2:

        chart = BarChart()

        chart.title = "Daily Sales"

        chart.y_axis.title = "Sales Revenue"

        chart.x_axis.title = "Date"

        data = Reference(
            ws_daily,
            min_col=2,
            min_row=1,
            max_row=ws_daily.max_row
        )

        categories = Reference(
            ws_daily,
            min_col=1,
            min_row=2,
            max_row=ws_daily.max_row
        )

        chart.add_data(
            data,
            titles_from_data=True
        )

        chart.set_categories(
            categories
        )

        chart.height = 8
        chart.width = 16

        ws_daily.add_chart(
            chart,
            "D2"
        )

    wb.save(excel_path)

    # ======================================
    # CREATE PNG CHART
    # ======================================

    create_chart(
        daily,
        chart_path
    )

    stats = {

        "total_sales": total_sales,

        "total_orders": total_orders,

        "average_order": average_order,

        "best_product": (
            top_products.iloc[0]["product_name"]
            if not top_products.empty
            else "N/A"
        )
    }

    return excel_path, chart_path, stats


# ==========================================
# 6. SEND EMAIL
# ==========================================

def send_email(
    config,
    excel_path,
    chart_path,
    stats
):

    sender = config.get("sender_email")

    recipient = config.get("recipient_email")

    if not sender or not recipient:

        raise ValueError(
            "sender_email and recipient_email are required"
        )

    password_name = config[
        "password_env_var"
    ]

    password = os.environ.get(
        password_name
    )

    if not password:

        raise ValueError(
            f"Environment variable {password_name} is missing"
        )

    message = EmailMessage()

    message["Subject"] = (
        "Daily Sales Report - "
        + datetime.now().strftime("%Y-%m-%d")
    )

    message["From"] = sender

    message["To"] = recipient

    message.set_content(
        f"""
Hello,

Your daily sales report is ready.

SHOP: {config['shop_name']}

TOTAL SALES: {stats['total_sales']:.2f}

TOTAL ORDERS: {stats['total_orders']}

AVERAGE ORDER VALUE: {stats['average_order']:.2f}

BEST SELLING PRODUCT: {stats['best_product']}

The Excel report and chart are attached.

Best regards,
Daily Sales Automation Bot
"""
    )

    # Attach Excel

    with open(excel_path, "rb") as file:

        message.add_attachment(
            file.read(),
            maintype="application",
            subtype=(
                "vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            filename=excel_path.name
        )

    # Attach PNG chart

    with open(chart_path, "rb") as file:

        message.add_attachment(
            file.read(),
            maintype="image",
            subtype="png",
            filename=chart_path.name
        )

    context = ssl.create_default_context()

    with smtplib.SMTP_SSL(
        config["smtp_server"],
        int(config["smtp_port"]),
        context=context
    ) as server:

        server.login(
            sender,
            password
        )

        server.send_message(message)

    print("Email sent successfully!")


# ==========================================
# 7. MAIN
# ==========================================

def main():

    setup_logging()

    parser = argparse.ArgumentParser(
        description="Daily Sales Report Automation Bot"
    )

    parser.add_argument(
        "--input",
        default="orders.csv"
    )

    parser.add_argument(
        "--output",
        default="output"
    )

    parser.add_argument(
        "--no-email",
        "--dry-run",
        action="store_true",
        dest="dry_run",
        help="Generate reports without sending email"
    )

    args = parser.parse_args()

    try:

        print("\nStarting Daily Sales Bot...\n")

        config = load_config()

        # Optional email configuration validation
        if not args.dry_run:
            if not config.get("sender_email") or not config.get("recipient_email"):
                raise ValueError(
                    "sender_email and recipient_email are required for email sending"
                )

        csv_path = BASE_DIR / args.input

        output_dir = BASE_DIR / args.output

        # Load data

        print("Loading orders...")

        df = load_orders(
            csv_path,
            config["excluded_statuses"]
        )

        print(
            f"Loaded {len(df)} valid order rows"
        )

        # Generate reports

        print("Generating Excel report...")

        excel_path, chart_path, stats = (
            create_excel_report(
                df,
                config["shop_name"],
                output_dir
            )
        )

        print("\nReports generated successfully!")

        print(f"Excel: {excel_path}")

        print(f"Chart: {chart_path}")

        print(
            f"Total Sales: {stats['total_sales']:.2f}"
        )

        print(
            f"Total Orders: {stats['total_orders']}"
        )

        # Email

        if args.dry_run:

            print(
                "\nDRY RUN: Email sending skipped."
            )

        else:

            print("\nSending email...")

            send_email(
                config,
                excel_path,
                chart_path,
                stats
            )

        print(
            "\nProcess completed successfully!"
        )

    except Exception as error:

        logging.exception(
            "Application failed"
        )

        print(
            f"\nERROR: {error}"
        )

        print(
            f"Check error log: {LOG_FILE}"
        )

        sys.exit(1)


if __name__ == "__main__":

    main()