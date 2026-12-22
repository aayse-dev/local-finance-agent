import os
import re
import json
import sqlite3
import argparse
import calendar
import unicodedata

from pathlib import Path
from datetime import datetime, date

import pandas as pd


# ============================================================
# CONFIGURATION
# ============================================================

BASE_DIR = Path(__file__).resolve().parent.parent

EXCEL_PATH = Path(
    os.getenv("FINANCE_EXCEL_PATH", BASE_DIR / "data" / "finances.xlsx")
)

DB_PATH = Path(
    os.getenv("FINANCE_DB_PATH", BASE_DIR / "data" / "finance_history.db")
)

HEADER_ROW = 2

MONTH_NAMES = {
    # English
    "jan": 1, "january": 1,
    "feb": 2, "february": 2,
    "mar": 3, "march": 3,
    "apr": 4, "april": 4,
    "may": 5,
    "jun": 6, "june": 6,
    "jul": 7, "july": 7,
    "aug": 8, "august": 8,
    "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10,
    "nov": 11, "november": 11,
    "dec": 12, "december": 12,

    # German
    "januar": 1,
    "februar": 2,
    "märz": 3, "maerz": 3,
    "april": 4,
    "mai": 5,
    "juni": 6,
    "juli": 7,
    "august": 8,
    "september": 9,
    "okt": 10, "oktober": 10,
    "november": 11,
    "dez": 12, "dezember": 12,
}


# ============================================================
# GENERAL HELPERS
# ============================================================

def normalize_text(value):
    if pd.isna(value):
        return ""

    text = str(value).strip().lower()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(
        char for char in text
        if not unicodedata.combining(char)
    )

    return re.sub(r"\s+", " ", text)


def parse_amount(value):
    if pd.isna(value) or value == "":
        return 0.0

    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()
    text = text.replace("€", "").replace("EUR", "")
    text = text.replace(" ", "")

    # German format: 1.234,56
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")

    elif "," in text:
        text = text.replace(",", ".")

    try:
        return float(text)
    except ValueError:
        return 0.0


def money_sum(values):
    return round(sum(parse_amount(value) for value in values), 2)


def money_output(value):
    return round(float(value or 0), 2)


def normalize_month(value):
    if pd.isna(value):
        return None

    if isinstance(value, (datetime, date, pd.Timestamp)):
        return value.strftime("%Y-%m")

    text = str(value).strip()

    if not text:
        return None

    # Format: YYYY-MM, YYYY/MM, YYYY.MM
    match = re.fullmatch(r"(\d{4})[-/.](\d{1,2})", text)

    if match:
        year = int(match.group(1))
        month = int(match.group(2))

        if year >= 1900 and 1 <= month <= 12:
            return f"{year:04d}-{month:02d}"

    # Format: MM-YYYY, MM/YYYY, MM.YYYY
    match = re.fullmatch(r"(\d{1,2})[-/.](\d{4})", text)

    if match:
        month = int(match.group(1))
        year = int(match.group(2))

        if year >= 1900 and 1 <= month <= 12:
            return f"{year:04d}-{month:02d}"

    # English and German month names
    normalized = normalize_text(text)

    year_match = re.search(r"\b(19\d{2}|20\d{2})\b", text)

    if year_match:
        year = int(year_match.group(1))

        for name, month_number in MONTH_NAMES.items():
            if normalized.startswith(name):
                return f"{year:04d}-{month_number:02d}"

    # Fallback
    try:
        parsed = pd.to_datetime(text, errors="coerce", dayfirst=True)

        if not pd.isna(parsed) and parsed.year >= 1900:
            return parsed.strftime("%Y-%m")
    except Exception:
        pass

    return None


def normalize_type(value):
    text = normalize_text(value)

    income_values = {
        "income",
        "einnahme",
        "einnahmen",
        "salary",
        "gehalt",
        "lohn",
        "einkommen",
    }

    expense_values = {
        "expense",
        "expenses",
        "ausgabe",
        "ausgaben",
        "kosten",
    }

    if text in income_values:
        return "income"

    if text in expense_values:
        return "expense"

    return text


def get_column(df, *names):
    """
    Finds a column using English or German column names.
    """

    normalized_columns = {
        normalize_text(column): column
        for column in df.columns
    }

    for name in names:
        key = normalize_text(name)

        if key in normalized_columns:
            return normalized_columns[key]

    return None


def get_value(row, *names, default=None):
    for name in names:
        normalized_name = normalize_text(name)

        for column in row.index:
            if normalize_text(column) == normalized_name:
                value = row[column]

                if not pd.isna(value):
                    return value

    return default


def clean_dataframe(df):
    df = df.copy()
    df.columns = [str(column).strip() for column in df.columns]

    df = df.dropna(how="all")

    return df


def read_excel_sheet(sheet_names, header=HEADER_ROW):
    """
    Loads the first existing sheet from a list of possible names.
    """

    if not EXCEL_PATH.exists():
        raise FileNotFoundError(
            f"Excel file not found: {EXCEL_PATH}"
        )

    excel = pd.ExcelFile(EXCEL_PATH)

    normalized_sheets = {
        normalize_text(name): name
        for name in excel.sheet_names
    }

    for sheet_name in sheet_names:
        normalized_name = normalize_text(sheet_name)

        if normalized_name in normalized_sheets:
            actual_name = normalized_sheets[normalized_name]

            df = pd.read_excel(
                EXCEL_PATH,
                sheet_name=actual_name,
                header=header
            )

            return clean_dataframe(df)

    raise ValueError(
        f"None of these sheets were found: {sheet_names}"
    )


# ============================================================
# DATE HELPERS
# ============================================================

def add_months(month, amount):
    year, month_number = map(int, month.split("-"))

    total = year * 12 + month_number - 1 + amount

    new_year = total // 12
    new_month = total % 12 + 1

    return f"{new_year:04d}-{new_month:02d}"


def months_until(start_month, end_month):
    start_year, start_m = map(int, start_month.split("-"))
    end_year, end_m = map(int, end_month.split("-"))

    return (end_year - start_year) * 12 + end_m - start_m


def parse_planned_month(value):
    return normalize_month(value)


def parse_month_list(value):
    """
    Parses values such as:
    3,8
    March, August
    3;8
    """

    if pd.isna(value) or str(value).strip() == "":
        return []

    text = str(value).replace(";", ",")
    result = []

    for part in text.split(","):
        part = part.strip()

        if not part:
            continue

        if part.isdigit():
            month_number = int(part)

            if 1 <= month_number <= 12:
                result.append(month_number)

        else:
            normalized = normalize_text(part)

            if normalized in MONTH_NAMES:
                result.append(MONTH_NAMES[normalized])

    return sorted(set(result))


# ============================================================
# TRANSACTIONS
# ============================================================

def load_bookings():
    df = read_excel_sheet(
        ["Transactions", "Buchungen"],
        header=HEADER_ROW
    )

    person_col = get_column(df, "Person", "Name")
    type_col = get_column(df, "Type", "Typ", "Art")
    category_col = get_column(df, "Category", "Kategorie")
    subcategory_col = get_column(
        df, "Subcategory", "Unterkategorie"
    )
    amount_col = get_column(
        df, "Amount (EUR)", "Amount", "Betrag", "Betrag (EUR)"
    )
    month_col = get_column(
        df, "Month", "Monat", "Date", "Datum"
    )

    if amount_col is None or month_col is None or type_col is None:
        raise ValueError(
            "The Transactions sheet must contain Type, Amount and Month columns."
        )

    result = pd.DataFrame()

    result["Person"] = (
        df[person_col] if person_col else "Unknown"
    )

    result["Type"] = df[type_col].apply(normalize_type)

    result["Category"] = (
        df[category_col].fillna("Uncategorized")
        if category_col else "Uncategorized"
    )

    result["Subcategory"] = (
        df[subcategory_col].fillna("")
        if subcategory_col else ""
    )

    result["Amount"] = df[amount_col].apply(parse_amount)

    result["Month"] = df[month_col].apply(normalize_month)

    result = result.dropna(subset=["Month"])

    result = result[
        result["Type"].isin(["income", "expense"])
    ].copy()

    # Backward compatibility with the Streamlit dashboard
    result["month_key"] = result["Month"]

    return result


def calculate_booking_summary(month=None):
    df = load_bookings()

    if month:
        df = df[df["Month"] == month]

    income = money_sum(
        df.loc[df["Type"] == "income", "Amount"]
    )

    expenses = money_sum(
        df.loc[df["Type"] == "expense", "Amount"]
    )

    expenses_by_category = (
        df[df["Type"] == "expense"]
        .groupby("Category")["Amount"]
        .sum()
        .round(2)
        .to_dict()
    )

    return {
        "income_from_transactions": income,
        "transaction_expenses": expenses,
        "expenses_by_category": expenses_by_category,
        "transaction_count": len(df),
    }


# ============================================================
# RECURRING COSTS
# ============================================================

def load_recurring_costs():
    df = read_excel_sheet(
        ["Recurring Costs", "Wiederkehrende Kosten"],
        header=HEADER_ROW
    )

    person_col = get_column(df, "Person", "Name")
    type_col = get_column(df, "Type", "Typ", "Art")
    category_col = get_column(df, "Category", "Kategorie")
    subcategory_col = get_column(
        df, "Subcategory", "Unterkategorie"
    )
    account_col = get_column(df, "Account", "Konto")
    amount_col = get_column(
        df, "Amount (EUR)", "Amount", "Betrag", "Betrag (EUR)"
    )
    interval_col = get_column(
        df, "Interval", "Intervall", "Frequency", "Häufigkeit"
    )

    if amount_col is None:
        raise ValueError(
            "The Recurring Costs sheet must contain an Amount column."
        )

    result = pd.DataFrame()

    result["Person"] = (
        df[person_col] if person_col else "Unknown"
    )

    result["Type"] = (
        df[type_col].apply(normalize_type)
        if type_col else "expense"
    )

    result["Category"] = (
        df[category_col].fillna("Uncategorized")
        if category_col else "Uncategorized"
    )

    result["Subcategory"] = (
        df[subcategory_col].fillna("")
        if subcategory_col else ""
    )

    result["Account"] = (
        df[account_col].fillna("")
        if account_col else ""
    )

    result["Amount"] = df[amount_col].apply(parse_amount)

    result["Interval"] = (
        df[interval_col].fillna("Monthly")
        if interval_col else "Monthly"
    )

    return result


def interval_factor(interval):
    """
    Converts a recurring interval into a monthly factor.
    """

    text = normalize_text(interval)

    factors = {
        "monthly": 1,
        "monatlich": 1,
        "every month": 1,

        "quarterly": 1 / 3,
        "vierteljaehrlich": 1 / 3,
        "vierteljährlich": 1 / 3,

        "every 2 months": 1 / 2,
        "every two months": 1 / 2,
        "alle 2 monate": 1 / 2,

        "semi-annually": 1 / 6,
        "biannually": 1 / 6,
        "halbjaehrlich": 1 / 6,
        "halbjährlich": 1 / 6,

        "annually": 1 / 12,
        "yearly": 1 / 12,
        "jaehrlich": 1 / 12,
        "jährlich": 1 / 12,
    }

    if text in factors:
        return factors[text]

    match = re.search(r"(\d+)\s*months?", text)

    if match:
        months = int(match.group(1))

        if months > 0:
            return 1 / months

    match = re.search(r"alle\s*(\d+)\s*monate?", text)

    if match:
        months = int(match.group(1))

        if months > 0:
            return 1 / months

    return 1


def analyze_recurring_costs():
    df = load_recurring_costs()

    monthly_income = 0.0
    monthly_expenses = 0.0

    items = []

    for _, row in df.iterrows():
        amount = parse_amount(row["Amount"])
        factor = interval_factor(row["Interval"])
        monthly_amount = amount * factor

        item_type = normalize_type(row["Type"])

        if item_type == "income":
            monthly_income += monthly_amount
        else:
            monthly_expenses += monthly_amount

        items.append({
            "category": str(row["Category"]),
            "subcategory": str(row["Subcategory"]),
            "type": item_type,
            "amount": money_output(amount),
            "interval": str(row["Interval"]),
            "monthly_amount": money_output(monthly_amount),
        })

    return {
        "monthly_recurring_income": money_output(monthly_income),
        "monthly_recurring_expenses": money_output(monthly_expenses),
        "recurring_costs": items,
    }


# ============================================================
# PLANNED EXPENSES
# ============================================================

def load_planned_expenses():
    df = read_excel_sheet(
        ["Planned Expenses", "Geplante Ausgaben"],
        header=0
    )

    category_col = get_column(df, "Category", "Kategorie")
    subcategory_col = get_column(
        df, "Subcategory", "Unterkategorie"
    )
    amount_col = get_column(
        df, "Amount (EUR)", "Amount", "Betrag", "Betrag (EUR)"
    )
    interval_col = get_column(
        df, "Interval (Months)", "Interval", "Intervall (Monate)",
        "Intervall"
    )
    payment_months_col = get_column(
        df, "Payment Months", "Zahlungsmonate"
    )
    start_date_col = get_column(
        df, "Start Date / Last Payment",
        "Last Payment", "Last Payment Date",
        "Letzte Zahlung", "Startdatum"
    )
    active_col = get_column(df, "Active", "Aktiv")

    if amount_col is None:
        raise ValueError(
            "The Planned Expenses sheet must contain an Amount column."
        )

    result = pd.DataFrame()

    result["Category"] = (
        df[category_col].fillna("Uncategorized")
        if category_col else "Uncategorized"
    )

    result["Subcategory"] = (
        df[subcategory_col].fillna("")
        if subcategory_col else ""
    )

    result["Amount"] = df[amount_col].apply(parse_amount)

    result["Interval"] = (
        df[interval_col] if interval_col else 12
    )

    result["Payment Months"] = (
        df[payment_months_col]
        if payment_months_col else ""
    )

    result["Last Payment"] = (
        df[start_date_col]
        if start_date_col else None
    )

    if active_col:
        result["Active"] = df[active_col].apply(
            lambda value: normalize_text(value)
            in {"yes", "ja", "true", "1", "active", "aktiv"}
        )
    else:
        result["Active"] = True

    return result


def get_interval_months(value):
    if pd.isna(value):
        return 12

    try:
        months = int(float(value))

        if months > 0:
            return months
    except (ValueError, TypeError):
        pass

    text = normalize_text(value)

    if text in {"monthly", "monatlich"}:
        return 1

    if text in {"quarterly", "vierteljaehrlich", "vierteljährlich"}:
        return 3

    if text in {"semi-annually", "halbjaehrlich", "halbjährlich"}:
        return 6

    if text in {"annually", "yearly", "jaehrlich", "jährlich"}:
        return 12

    match = re.search(r"(\d+)", text)

    if match:
        return max(1, int(match.group(1)))

    return 12


def analyze_planned_expenses(month=None):
    df = load_planned_expenses()

    forecast_period_months = 12

    today = date.today()

    current_month = (
        month
        if month
        else f"{today.year:04d}-{today.month:02d}"
    )

    period_end = add_months(
        current_month,
        forecast_period_months - 1
    )

    total_monthly_reserve = 0.0
    planned_items = []
    payments_by_month = {}

    for _, row in df.iterrows():

        if not bool(row["Active"]):
            continue

        amount = parse_amount(row["Amount"])
        interval_months = get_interval_months(row["Interval"])

        monthly_reserve = amount / interval_months

        total_monthly_reserve += monthly_reserve

        category = str(row["Category"])
        subcategory = str(row["Subcategory"])

        last_payment = parse_planned_month(
            row["Last Payment"]
        )

        payment_months = parse_month_list(
            row["Payment Months"]
        )

        next_payment = None
        scheduled_payments = []

        # Fixed payment months, e.g. March and August
        if payment_months:

            start_year = int(current_month[:4])
            end_year = int(period_end[:4])

            future_dates = []

            for year in range(start_year, start_year + 4):
                for payment_month in payment_months:

                    candidate = (
                        f"{year:04d}-{payment_month:02d}"
                    )

                    if candidate >= current_month:
                        future_dates.append(candidate)

                    if current_month <= candidate <= period_end:
                        scheduled_payments.append(candidate)

            if future_dates:
                next_payment = min(future_dates)

        # Recurring payments based on the last payment date
        elif last_payment:

            next_payment = add_months(
                last_payment,
                interval_months
            )

            while next_payment < current_month:
                next_payment = add_months(
                    next_payment,
                    interval_months
                )

            payment_date = next_payment

            while payment_date <= period_end:

                scheduled_payments.append(payment_date)

                payment_date = add_months(
                    payment_date,
                    interval_months
                )

        # No previous payment date available
        else:

            next_payment = add_months(
                current_month,
                interval_months
            )

            payment_date = next_payment

            while payment_date <= period_end:

                scheduled_payments.append(payment_date)

                payment_date = add_months(
                    payment_date,
                    interval_months
                )

        planned_items.append({
            "category": category,
            "subcategory": subcategory,
            "amount": money_output(amount),
            "interval_months": interval_months,
            "monthly_reserve": money_output(monthly_reserve),
            "next_payment": next_payment,
        })

        # Add every scheduled payment in the forecast period
        for payment_date in scheduled_payments:

            payments_by_month.setdefault(
                payment_date,
                []
            ).append({
                "category": category,
                "subcategory": subcategory,
                "amount": money_output(amount),
            })

    payments_by_month = dict(
        sorted(payments_by_month.items())
    )

    return {
        "planned_expenses": planned_items,
        "payments_by_month": payments_by_month,
        "total_monthly_reserve": money_output(
            total_monthly_reserve
        ),
        "forecast_period_months": forecast_period_months,
    }


# ============================================================
# SAVINGS GOALS
# ============================================================

def load_savings_goals():
    df = read_excel_sheet(
        ["Savings Goals", "Sparziele"],
        header=HEADER_ROW
    )

    goal_col = get_column(df, "Goal", "Ziel", "Name")
    target_col = get_column(
        df, "Target Amount (EUR)", "Target Amount",
        "Zielbetrag", "Zielbetrag (EUR)"
    )
    current_col = get_column(
        df, "Current Amount (EUR)", "Current Amount",
        "Aktueller Betrag", "Aktueller Betrag (EUR)"
    )
    monthly_col = get_column(
        df, "Monthly Contribution (EUR)",
        "Monthly Contribution", "Monatlicher Beitrag",
        "Monatlicher Beitrag (EUR)"
    )
    priority_col = get_column(df, "Priority", "Priorität")
    date_col = get_column(
        df, "Target Date", "Zieldatum", "Target Month"
    )

    result = pd.DataFrame()

    result["Goal"] = (
        df[goal_col].fillna("Unnamed goal")
        if goal_col else "Unnamed goal"
    )

    result["Target Amount"] = (
        df[target_col].apply(parse_amount)
        if target_col else 0
    )

    result["Current Amount"] = (
        df[current_col].apply(parse_amount)
        if current_col else 0
    )

    result["Monthly Contribution"] = (
        df[monthly_col].apply(parse_amount)
        if monthly_col else 0
    )

    result["Priority"] = (
        df[priority_col].fillna("")
        if priority_col else ""
    )

    result["Target Date"] = (
        df[date_col]
        if date_col else None
    )

    return result


def target_month(value):
    return normalize_month(value)


def analyze_savings_goals():
    df = load_savings_goals()

    goals = []

    total_target = 0.0
    total_current = 0.0
    total_monthly_contribution = 0.0

    for _, row in df.iterrows():
        target = parse_amount(row["Target Amount"])
        current = parse_amount(row["Current Amount"])
        monthly = parse_amount(row["Monthly Contribution"])

        remaining = max(0, target - current)

        progress = (
            current / target * 100
            if target > 0 else 0
        )

        target_date = target_month(row["Target Date"])

        months_needed = None

        if monthly > 0:
            months_needed = max(
                0,
                int((remaining + monthly - 0.01) // monthly)
            )

        goals.append({
            "goal": str(row["Goal"]),
            "target_amount": money_output(target),
            "current_amount": money_output(current),
            "remaining_amount": money_output(remaining),
            "monthly_contribution": money_output(monthly),
            "progress_percent": round(progress, 2),
            "priority": str(row["Priority"]),
            "target_date": target_date,
            "months_needed": months_needed,
        })

        total_target += target
        total_current += current
        total_monthly_contribution += monthly

    return {
        "savings_goals": goals,
        "total_target_amount": money_output(total_target),
        "total_current_amount": money_output(total_current),
        "total_monthly_contribution": money_output(
            total_monthly_contribution
        ),
    }


# ============================================================
# DATABASE
# ============================================================

def save_month_to_database(month, metrics):
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)

    connection = sqlite3.connect(DB_PATH)

    try:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS monthly_summary_v4 (
                month TEXT PRIMARY KEY,
                income REAL,
                booking_expenses REAL,
                recurring_expenses REAL,
                adjusted_surplus REAL,
                adjusted_savings_rate REAL
            )
        """)

        connection.execute("""
            INSERT OR REPLACE INTO monthly_summary_v4 (
                month,
                income,
                booking_expenses,
                recurring_expenses,
                adjusted_surplus,
                adjusted_savings_rate
            )
            VALUES (?, ?, ?, ?, ?, ?)
        """, (
            month,
            metrics["income_from_transactions"],
            metrics["transaction_expenses"],
            metrics["monthly_recurring_expenses"],
            metrics["available_amount_after_reserves"],
            metrics["savings_rate_after_reserves"],
        ))

        connection.commit()

    finally:
        connection.close()


# ============================================================
# MONTHLY FINANCIAL METRICS
# ============================================================

def calculate_monthly_metrics(month=None):

    bookings = load_bookings()

    if bookings.empty:
        raise ValueError("No transactions were found in the Excel file.")

    if month is None:
        month = max(bookings["Month"].dropna())

    month_bookings = bookings[
        bookings["Month"] == month
    ]

    income = money_sum(
        month_bookings.loc[
            month_bookings["Type"] == "income",
            "Amount"
        ]
    )

    transaction_expenses = money_sum(
        month_bookings.loc[
            month_bookings["Type"] == "expense",
            "Amount"
        ]
    )

    recurring = analyze_recurring_costs()

    recurring_income = recurring["monthly_recurring_income"]
    recurring_expenses = recurring["monthly_recurring_expenses"]

    planned = analyze_planned_expenses(month)

    monthly_reserve = planned["total_monthly_reserve"]

    total_expenses = (
        transaction_expenses + recurring_expenses
    )

    total_expenses_with_reserves = (
        total_expenses + monthly_reserve
    )

    surplus_before_fixed_costs = (
        income - transaction_expenses
    )

    surplus_after_fixed_costs = (
        income - transaction_expenses - recurring_expenses
    )

    available_after_reserves = (
        income
        - transaction_expenses
        - recurring_expenses
        - monthly_reserve
    )

    additional_saving_possible = max(
        0,
        available_after_reserves
    )

    savings_rate_transactions = (
        (income - transaction_expenses) / income * 100
        if income > 0 else 0
    )

    savings_rate_fixed = (
        surplus_after_fixed_costs / income * 100
        if income > 0 else 0
    )

    savings_rate_reserves = (
        available_after_reserves / income * 100
        if income > 0 else 0
    )

    expenses_by_category = (
        month_bookings[
            month_bookings["Type"] == "expense"
        ]
        .groupby("Category")["Amount"]
        .sum()
        .round(2)
        .to_dict()
    )

    goals = analyze_savings_goals()

    result = {
        "month": month,

        "income_from_transactions": money_output(income),
        "transaction_expenses": money_output(transaction_expenses),

        "monthly_recurring_income": money_output(recurring_income),
        "monthly_recurring_expenses": money_output(recurring_expenses),

        "total_expenses_including_fixed_costs": money_output(
            total_expenses
        ),

        "monthly_reserve_for_planned_expenses": money_output(
            monthly_reserve
        ),

        "total_expenses_including_reserves": money_output(
            total_expenses_with_reserves
        ),

        "surplus_before_fixed_costs": money_output(
            surplus_before_fixed_costs
        ),

        "surplus_after_fixed_costs": money_output(
            surplus_after_fixed_costs
        ),

        "available_amount_after_reserves": money_output(
            available_after_reserves
        ),

        "additional_saving_possible": money_output(
            additional_saving_possible
        ),

        "savings_rate_after_transactions": round(
            savings_rate_transactions, 2
        ),

        "savings_rate_after_fixed_costs": round(
            savings_rate_fixed, 2
        ),

        "savings_rate_after_reserves": round(
            savings_rate_reserves, 2
        ),

        "expenses_by_category": expenses_by_category,

        "recurring_costs": recurring["recurring_costs"],

        "planned_expenses": planned["planned_expenses"],

        "payments_by_month": planned["payments_by_month"],

        "total_monthly_reserve": planned["total_monthly_reserve"],

        "forecast_period_months": planned["forecast_period_months"],

        "savings_goals": goals["savings_goals"],

        "unrecognized_transaction_types": [],

        "notes": [],
    }

    save_month_to_database(month, result)

    return result


# ============================================================
# FORECAST
# ============================================================

def calculate_forecast():
    bookings = load_bookings()

    months = sorted(
        bookings["Month"].dropna().unique()
    )

    if not months:
        return {
            "forecast": [],
            "forecast_period_months": [3, 6, 12],
            "message": "No historical transactions available.",
        }

    historical_values = []

    for month in months:
        metrics = calculate_monthly_metrics(month)

        historical_values.append(
            metrics["available_amount_after_reserves"]
        )

    average_available = (
        sum(historical_values) / len(historical_values)
        if historical_values else 0
    )

    latest_month = months[-1]

    forecast = []

    for period in [3, 6, 12]:
        forecast_month = add_months(latest_month, period)

        forecast.append({
            "period_months": period,
            "forecast_month": forecast_month,
            "average_monthly_available_amount": money_output(
                average_available
            ),
            "estimated_total_available_amount": money_output(
                average_available * period
            ),
        })

    return {
        "forecast": forecast,
        "forecast_period_months": [3, 6, 12],
        "historical_months_analyzed": len(months),
        "average_monthly_available_amount": money_output(
            average_available
        ),
    }


# ============================================================
# OUTPUT MODES
# ============================================================

def get_summary(month=None):
    return calculate_monthly_metrics(month)


def get_bookings(month=None):
    bookings = load_bookings()

    if month:
        bookings = bookings[
            bookings["Month"] == month
        ]

    return {
        "month": month,
        "income_from_transactions": money_output(
            money_sum(
                bookings.loc[
                    bookings["Type"] == "income",
                    "Amount"
                ]
            )
        ),
        "transaction_expenses": money_output(
            money_sum(
                bookings.loc[
                    bookings["Type"] == "expense",
                    "Amount"
                ]
            )
        ),
        "transactions": [
            {
                "month": row["Month"],
                "type": row["Type"],
                "category": str(row["Category"]),
                "subcategory": str(row["Subcategory"]),
                "amount": money_output(row["Amount"]),
            }
            for _, row in bookings.iterrows()
        ],
    }


def get_recurring():
    return analyze_recurring_costs()


def get_goals():
    return analyze_savings_goals()


def get_planned(month=None):
    return analyze_planned_expenses(month)


# ============================================================
# COMMAND LINE INTERFACE
# ============================================================

def main():

    parser = argparse.ArgumentParser(
        description="Local Finance Analysis Engine"
    )

    parser.add_argument(
        "--mode",
        choices=[
            "summary",
            "bookings",
            "recurring",
            "forecast",
            "goals",
            "planned",
        ],
        default="summary",
    )

    parser.add_argument(
        "--month",
        type=str,
        default=None,
        help="Month in YYYY-MM format",
    )

    args = parser.parse_args()

    if args.month:
        if not re.fullmatch(
            r"\d{4}-(0[1-9]|1[0-2])",
            args.month
        ):
            raise ValueError(
                "Month must be provided in YYYY-MM format."
            )

    if args.mode == "summary":
        result = get_summary(args.month)

    elif args.mode == "bookings":
        result = get_bookings(args.month)

    elif args.mode == "recurring":
        result = get_recurring()

    elif args.mode == "forecast":
        result = calculate_forecast()

    elif args.mode == "goals":
        result = get_goals()

    elif args.mode == "planned":
        result = get_planned(args.month)

    else:
        raise ValueError("Unsupported analysis mode.")

    print(
        json.dumps(
            result,
            ensure_ascii=False,
            indent=2,
            default=str
        )
    )


if __name__ == "__main__":
    main()