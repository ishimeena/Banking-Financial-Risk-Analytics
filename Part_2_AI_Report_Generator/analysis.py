import pandas as pd


def calculate_kpis(data):

    customer_df = data["Customer_Details"]
    loan_df = data["Loan_Applications"]
    repayment_df = data["Repayment_History"]

    # Clean column names
    customer_df.columns = customer_df.columns.str.strip()
    loan_df.columns = loan_df.columns.str.strip()
    repayment_df.columns = repayment_df.columns.str.strip()

    total_customers = customer_df["Customer_ID"].nunique()

    total_loans = loan_df["Loan_ID"].nunique()

    total_loan_amount = loan_df["Loan_Amount"].sum()

    repayments_received = repayment_df["Amount_Paid"].sum()

    outstanding_amount = (
        repayment_df["Amount_Due"]
        - repayment_df["Amount_Paid"]
    ).sum()

    # Safe overdue calculation
    overdue_accounts = 0

    if "Overdue_Days" in repayment_df.columns:

        overdue_column = pd.to_numeric(
            repayment_df["Overdue_Days"],
            errors="coerce"
        )

        overdue_accounts = (
            overdue_column > 0
        ).sum()

    return {
        "Total Customers": total_customers,
        "Total Loans": total_loans,
        "Total Loan Amount": total_loan_amount,
        "Repayments Received": repayments_received,
        "Outstanding Amount": outstanding_amount,
        "Overdue Accounts": overdue_accounts
    }