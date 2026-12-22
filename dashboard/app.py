
import sqlite3
import sys
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st


# ---------------------------------------------------------
# 1. IMPORT FINANCE ENGINE
# ---------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE_DIR))

from engine.finance_engine import (
    DB_PATH,
    load_bookings,
    calculate_monthly_metrics,
    calculate_forecast,
    analyze_planned_expenses,
)


# ---------------------------------------------------------
# 2. STREAMLIT CONFIGURATION
# ---------------------------------------------------------

st.set_page_config(
    page_title="My Finance Dashboard",
    page_icon="📊",
    layout="wide",
)

st.title("📊 My Finance Dashboard")

st.caption(
    "Local analysis of your financial data "
    "based on Excel and SQLite."
)


# ---------------------------------------------------------
# 3. HELPER FUNCTIONS
# ---------------------------------------------------------

def to_number(value):
    """Safely converts a value into a number."""
    try:
        if value is None:
            return 0.0
        return float(value)
    except (ValueError, TypeError):
        return 0.0


def euro(value):
    """Formats amounts using the English currency format."""
    return f"€{to_number(value):,.2f}"


def load_history():
    """Loads historical monthly financial data from SQLite."""

    if not Path(DB_PATH).exists():
        return pd.DataFrame()

    with sqlite3.connect(DB_PATH) as conn:

        tables = pd.read_sql_query(
            """
            SELECT name
            FROM sqlite_master
            WHERE type = 'table'
            """,
            conn,
        )

        if "monthly_summary_v4" not in tables["name"].tolist():
            return pd.DataFrame()

        return pd.read_sql_query(
            """
            SELECT *
            FROM monthly_summary_v4
            ORDER BY month
            """,
            conn,
        )


def safe_progress(value):
    """Returns a valid progress value between 0 and 1."""

    if value is None:
        return None

    try:
        return min(max(float(value) / 100, 0.0), 1.0)
    except (ValueError, TypeError):
        return None


# ---------------------------------------------------------
# 4. LOAD EXCEL DATA
# ---------------------------------------------------------

try:
    bookings_df = load_bookings()

    if "month_key" in bookings_df.columns:
        month_column = "month_key"
    elif "Month" in bookings_df.columns:
        month_column = "Month"
    else:
        raise ValueError(
            "The transaction data does not contain a month column."
        )

    available_months = sorted(
        bookings_df[month_column]
        .dropna()
        .unique()
        .tolist(),
        reverse=True,
    )

except Exception as exc:
    st.error(f"Error loading financial data: {exc}")
    st.stop()


if not available_months:
    st.warning("No valid transaction months were found.")
    st.stop()


# ---------------------------------------------------------
# 5. SIDEBAR
# ---------------------------------------------------------

with st.sidebar:

    st.header("Controls")

    selected_month = st.selectbox(
        "Select Month",
        options=available_months,
        index=0,
    )

    if st.button(
        "🔄 Reload Data",
        use_container_width=True,
    ):
        st.rerun()

    st.divider()

    st.caption("Data Source: Local Excel Workbook")
    st.caption("History: Local SQLite Database")


# ---------------------------------------------------------
# 6. FINANCIAL CALCULATIONS
# ---------------------------------------------------------

try:

    data = calculate_monthly_metrics(selected_month)

    forecast_data = calculate_forecast()

    planned_data = analyze_planned_expenses(selected_month)

except Exception as exc:

    st.error(f"Error calculating financial data: {exc}")
    st.stop()


if isinstance(data, dict) and "error" in data:
    st.error(data["error"])
    st.stop()


# ---------------------------------------------------------
# 7. MONTHLY FINANCIAL OVERVIEW
# ---------------------------------------------------------

st.subheader(f"Financial Overview – {selected_month}")

income = data["income_from_transactions"]

booking_expenses = data["transaction_expenses"]

recurring_income = data["monthly_recurring_income"]

recurring_expenses = data["monthly_recurring_expenses"]

total_expenses = data["total_expenses_including_fixed_costs"]

surplus = data["surplus_after_fixed_costs"]

monthly_reserve = data["monthly_reserve_for_planned_expenses"]

available_amount = data["available_amount_after_reserves"]


k1, k2, k3, k4 = st.columns(4)

k1.metric(
    "Monthly Income",
    euro(income),
)

k2.metric(
    "Transaction Expenses",
    euro(booking_expenses),
)

k3.metric(
    "Monthly Recurring Expenses",
    euro(recurring_expenses),
)

k4.metric(
    "Surplus After Fixed Costs",
    euro(surplus),
)


st.divider()

st.subheader("Available Amount After All Expenses")


c1, c2, c3 = st.columns(3)

c1.metric(
    "Total Expenses Including Fixed Costs",
    euro(total_expenses),
)

c2.metric(
    "Monthly Reserves",
    euro(monthly_reserve),
)

c3.metric(
    "Available After Expenses and Reserves",
    euro(available_amount),
)


if to_number(available_amount) > 0:

    st.success(
        f"{euro(available_amount)} remains after all "
        "considered expenses and reserves. "
        "This amount is potentially available for additional savings."
    )

else:

    st.warning(
        "After all considered expenses and reserves, "
        "no positive amount remains for additional savings."
    )


# ---------------------------------------------------------
# 8. EXPENSE ANALYSIS
# ---------------------------------------------------------

st.divider()

st.subheader("Expense Analysis")

col_left, col_right = st.columns(2)


with col_left:

    st.markdown("**Transaction Expenses by Category**")

    category_data = data.get("expenses_by_category", {})

    category_df = pd.DataFrame(
        [
            {
                "Category": category,
                "Amount (€)": to_number(amount),
            }
            for category, amount in category_data.items()
        ]
    )

    if not category_df.empty:

        category_df = category_df.sort_values(
            "Amount (€)",
            ascending=False,
        )

        fig_category = px.bar(
            category_df,
            x="Category",
            y="Amount (€)",
            text="Amount (€)",
        )

        fig_category.update_traces(
            texttemplate="€%{text:,.2f}",
            textposition="outside",
        )

        fig_category.update_layout(
            showlegend=False,
            xaxis_title="",
            yaxis_title="Amount (€)",
        )

        st.plotly_chart(
            fig_category,
            use_container_width=True,
        )

    else:

        st.info(
            "No categorized expenses are available for this month."
        )


with col_right:

    st.markdown("**Fixed Costs vs. Variable Expenses**")

    cost_df = pd.DataFrame(
        {
            "Expense Type": [
                "Fixed Costs",
                "Variable Transaction Expenses",
            ],
            "Amount (€)": [
                to_number(recurring_expenses),
                to_number(booking_expenses),
            ],
        }
    )

    cost_df = cost_df[cost_df["Amount (€)"] > 0]

    if not cost_df.empty:

        fig_cost = px.pie(
            cost_df,
            names="Expense Type",
            values="Amount (€)",
            hole=0.45,
        )

        fig_cost.update_traces(
            textinfo="label+percent+value",
        )

        st.plotly_chart(
            fig_cost,
            use_container_width=True,
        )

    else:

        st.info("No expenses are available for this month.")


# ---------------------------------------------------------
# 9. SAVINGS GOALS
# ---------------------------------------------------------

st.divider()

st.subheader("🎯 My Savings Goals")


goals_data = data.get("savings_goals", [])

if isinstance(goals_data, dict):

    goals = goals_data.get("savings_goals", [])

elif isinstance(goals_data, list):

    goals = goals_data

else:

    goals = []


st.caption(
    "Track your long-term savings goals here. "
    "Monthly savings contributions are not currently "
    "included as fixed expenses."
)


g1, g2 = st.columns(2)

g1.metric(
    "Number of Savings Goals",
    len(goals),
)


emergency = next(
    (
        goal for goal in goals
        if "emergency fund" in str(goal.get("goal", "")).lower()
        or "notgroschen" in str(goal.get("goal", "")).lower()
    ),
    None,
)


if emergency:

    g2.metric(
        "Emergency Fund – Current Balance",
        euro(emergency.get("current_amount", 0)),
    )


if goals:

    for goal in goals:

        with st.container(border=True):

            st.markdown(
                f"**{goal.get('goal', 'Unnamed Goal')}**"
            )

            current = to_number(
                goal.get("current_amount", 0)
            )

            target = to_number(
                goal.get("target_amount", 0)
            )

            remaining = to_number(
                goal.get("remaining_amount", 0)
            )

            monthly_contribution = to_number(
                goal.get("monthly_contribution", 0)
            )

            progress = goal.get("progress_percent")

            st.caption(
                f"Priority: {goal.get('priority', 'Not specified')} · "
                f"Target Date: {goal.get('target_date') or 'Not specified'}"
            )

            st.write(
                f"{euro(current)} of {euro(target)}"
            )

            progress_value = safe_progress(progress)

            if progress_value is not None:

                st.progress(progress_value)

                st.caption(
                    f"Progress: {float(progress):.1f}%"
                )

            else:

                st.caption(
                    "No progress information is available."
                )

            c1, c2, c3 = st.columns(3)

            c1.metric(
                "Remaining Amount",
                euro(remaining),
            )

            c2.metric(
                "Monthly Contribution",
                euro(monthly_contribution),
            )

            c3.metric(
                "Target Date",
                goal.get("target_date") or "Not specified",
            )


else:

    st.info("No savings goals have been added yet.")


if emergency:

    st.markdown("**Emergency Fund Progress**")

    emergency_progress = safe_progress(
        emergency.get("progress_percent")
    )

    if emergency_progress is not None:

        st.progress(emergency_progress)

        st.caption(
            f"{float(emergency['progress_percent']):.1f}% "
            "of the target amount reached"
        )


# ---------------------------------------------------------
# 10. PLANNED EXPENSES
# ---------------------------------------------------------

st.divider()

st.header("Planned Expenses")


planned_items = planned_data.get("planned_expenses", [])

payments_by_month = planned_data.get("payments_by_month", {})

total_monthly_reserve = planned_data.get(
    "total_monthly_reserve", 0
)

forecast_period = planned_data.get(
    "forecast_period_months", 12
)


p1, p2 = st.columns(2)

p1.metric(
    "Total Monthly Reserve",
    euro(total_monthly_reserve),
)

p2.metric(
    "Forecast Period",
    f"{forecast_period} months",
)


st.caption(
    f"Selected Month: {selected_month}"
)


# Individual planned expenses

st.subheader("Planned Expense Overview")


if planned_items:

    details_rows = []

    for item in planned_items:

        details_rows.append(
            {
                "Category": item.get("category", ""),
                "Subcategory": item.get("subcategory", ""),
                "Amount (€)": euro(item.get("amount", 0)),
                "Interval (Months)": item.get("interval_months", 0),
                "Monthly Reserve (€)": euro(
                    item.get("monthly_reserve", 0)
                ),
                "Next Payment": item.get("next_payment") or "Not specified",
            }
        )

    details_df = pd.DataFrame(details_rows)

    st.dataframe(
        details_df,
        use_container_width=True,
        hide_index=True,
    )

else:

    st.info("No planned expenses are currently available.")


# Upcoming payments by month

st.subheader("Upcoming Payments")


if payments_by_month:

    payment_rows = []

    for payment_month, payment_items in payments_by_month.items():

        for payment in payment_items:

            payment_rows.append(
                {
                    "Payment Month": payment_month,
                    "Category": payment.get("category", ""),
                    "Subcategory": payment.get("subcategory", ""),
                    "Amount (€)": euro(payment.get("amount", 0)),
                }
            )

    payments_df = pd.DataFrame(payment_rows)

    if not payments_df.empty:

        payments_df = payments_df.sort_values(
            ["Payment Month", "Category", "Subcategory"]
        )

        st.dataframe(
            payments_df,
            use_container_width=True,
            hide_index=True,
        )

else:

    st.info(
        "No upcoming payments are listed in the evaluated period."
    )


# ---------------------------------------------------------
# 11. HISTORICAL FINANCIAL DEVELOPMENT
# ---------------------------------------------------------

st.divider()

st.subheader("📈 Historical Financial Development")


history_df = load_history()


if not history_df.empty:

    required_columns = [
        "month",
        "income",
        "booking_expenses",
        "recurring_expenses",
        "adjusted_surplus",
        "adjusted_savings_rate",
    ]

    missing_columns = [
        column for column in required_columns
        if column not in history_df.columns
    ]

    if missing_columns:

        st.warning(
            "The historical database is missing required columns: "
            + ", ".join(missing_columns)
        )

    else:

        tab1, tab2, tab3 = st.tabs(
            [
                "Income and Expenses",
                "Available Amount",
                "Savings Rate",
            ]
        )

        with tab1:

            trend_df = history_df.melt(
                id_vars=["month"],
                value_vars=[
                    "income",
                    "booking_expenses",
                    "recurring_expenses",
                ],
                var_name="Category",
                value_name="Amount (€)",
            )

            trend_df["Category"] = trend_df["Category"].map(
                {
                    "income": "Transaction Income",
                    "booking_expenses": "Transaction Expenses",
                    "recurring_expenses": "Recurring Expenses",
                }
            )

            fig_trend = px.bar(
                trend_df,
                x="month",
                y="Amount (€)",
                color="Category",
                barmode="group",
            )

            fig_trend.update_layout(
                xaxis_title="Month",
                yaxis_title="Amount (€)",
            )

            st.plotly_chart(
                fig_trend,
                use_container_width=True,
            )

        with tab2:

            fig_surplus = px.line(
                history_df,
                x="month",
                y="adjusted_surplus",
                markers=True,
                labels={
                    "month": "Month",
                    "adjusted_surplus": "Available Amount After Reserves (€)",
                },
            )

            st.plotly_chart(
                fig_surplus,
                use_container_width=True,
            )

        with tab3:

            fig_savings = px.line(
                history_df,
                x="month",
                y="adjusted_savings_rate",
                markers=True,
                labels={
                    "month": "Month",
                    "adjusted_savings_rate": "Savings Rate (%)",
                },
            )

            st.plotly_chart(
                fig_savings,
                use_container_width=True,
            )

else:

    st.info(
        "No historical data is currently available in the SQLite database."
    )


# ---------------------------------------------------------
# 12. FINANCIAL FORECAST
# ---------------------------------------------------------

st.divider()

st.subheader("🔮 Financial Forecast")


if isinstance(forecast_data, dict) and "error" in forecast_data:

    st.warning(forecast_data["error"])

else:

    forecast_entries = forecast_data.get("forecast", [])

    average_available = forecast_data.get(
        "average_monthly_available_amount"
    )

    historical_months = forecast_data.get(
        "historical_months_analyzed", 0
    )


    if average_available is not None:

        f1, f2 = st.columns(2)

        f1.metric(
            "Average Monthly Available Amount",
            euro(average_available),
        )

        f2.metric(
            "Historical Months Analyzed",
            historical_months,
        )

        if to_number(average_available) > 0:

            st.success(
                f"Based on historical data, an average of "
                f"{euro(average_available)} per month "
                "remains available after expenses and reserves."
            )

        else:

            st.warning(
                "Based on historical data, no positive average "
                "amount remains available after expenses and reserves."
            )


    if forecast_entries:

        forecast_rows = []

        for entry in forecast_entries:

            forecast_rows.append(
                {
                    "Forecast Period": (
                        f"{entry.get('period_months')} months"
                    ),
                    "Forecast Month": entry.get(
                        "forecast_month", "Not specified"
                    ),
                    "Average Monthly Available Amount": euro(
                        entry.get("average_monthly_available_amount", 0)
                    ),
                    "Estimated Total Available Amount": euro(
                        entry.get("estimated_total_available_amount", 0)
                    ),
                }
            )

        forecast_df = pd.DataFrame(forecast_rows)

        st.dataframe(
            forecast_df,
            use_container_width=True,
            hide_index=True,
        )

    else:

        st.info(
            "No forecast data is currently available."
        )


# ---------------------------------------------------------
# 13. DATA NOTES
# ---------------------------------------------------------

with st.expander("Calculation Notes"):

    for hint in data.get("notes", []):

        st.write(f"• {hint}")

    st.caption(
        "All analyses are based on the available records. "
        "The forecast represents a simplified scenario based "
        "on historical data and is not a guarantee of future results."
    )
