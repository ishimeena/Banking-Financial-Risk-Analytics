"""
==================================================
BANKING FINANCIAL RISK ANALYTICS
Dataset Generator
==================================================
"""

import random
import os
import numpy as np
import pandas as pd

from faker import Faker
from datetime import timedelta

from config import *
from validation import run_all_validations

# ==================================================
# INITIALIZATION
# ==================================================

fake = Faker("en_IN")

random.seed(42)
np.random.seed(42)

print("=" * 60)
print("BANKING FINANCIAL RISK ANALYTICS")
print("=" * 60)
print("Generating Dataset...\n")

# ==================================================
# CREATE DATA FOLDERS
# ==================================================

os.makedirs("../data/raw", exist_ok=True)

# ==================================================
# BRANCH DETAILS
# ==================================================

branches = []

for i in range(1, NUM_BRANCHES + 1):

    branches.append([
        f"BR{i:03}",
        f"Branch_{i}",
        random.choice(CITIES),
        random.choice(REGIONS)
    ])

branch_df = pd.DataFrame(
    branches,
    columns=[
        "Branch_ID",
        "Branch_Name",
        "City",
        "Region"
    ]
)

print("✅ Branch_Details Created")

# ==================================================
# CUSTOMER DETAILS
# ==================================================

customers = []

for i in range(1, NUM_CUSTOMERS + 1):

    customers.append([
        f"CUST{i:04}",
        fake.name(),
        random.randint(MIN_AGE, MAX_AGE),
        random.choice(EMPLOYMENT_TYPES),
        random.randint(MIN_INCOME, MAX_INCOME),
        random.choice(CITIES),
        random.choice(branch_df["Branch_ID"].tolist())
    ])

customer_df = pd.DataFrame(
    customers,
    columns=[
        "Customer_ID",
        "Customer_Name",
        "Age",
        "Employment_Type",
        "Monthly_Income",
        "City",
        "Branch_ID"
    ]
)

print("✅ Customer_Details Created")

# ==================================================
# LOAN APPLICATIONS
# ==================================================

loans = []

for i in range(1, NUM_LOANS + 1):

    customer_id = random.choice(
        customer_df["Customer_ID"].tolist()
    )

    loan_amount = random.randint(
        MIN_LOAN_AMOUNT,
        MAX_LOAN_AMOUNT
    )

    tenure = random.choice(
        TENURE_OPTIONS
    )

    emi_amount = round(
        loan_amount / tenure,
        2
    )

    customer_branch = customer_df.loc[
        customer_df["Customer_ID"] == customer_id,
        "Branch_ID"
    ].values[0]

    loans.append([
        f"LN{i:05}",
        customer_id,
        random.choice(LOAN_TYPES),
        loan_amount,
        round(
            random.uniform(
                MIN_INTEREST_RATE,
                MAX_INTEREST_RATE
            ),
            2
        ),
        tenure,
        emi_amount,
        fake.date_between(
            start_date="-3y",
            end_date="today"
        ),
        random.choice(LOAN_STATUS),
        customer_branch
    ])

loan_df = pd.DataFrame(
    loans,
    columns=[
        "Loan_ID",
        "Customer_ID",
        "Loan_Type",
        "Loan_Amount",
        "Interest_Rate",
        "Loan_Tenure_Months",
        "EMI_Amount",
        "Application_Date",
        "Loan_Status",
        "Branch_ID"
    ]
)

print("✅ Loan_Applications Created")

# ==================================================
# REPAYMENT HISTORY
# ==================================================

repayments = []

for i in range(1, NUM_REPAYMENTS + 1):

    loan_id = random.choice(
        loan_df["Loan_ID"].tolist()
    )

    due_date = fake.date_between(
        start_date="-2y",
        end_date="today"
    )

    payment_status = random.choice(
        PAYMENT_STATUS
    )

    amount_due = random.randint(
        MIN_PAYMENT_AMOUNT,
        MAX_PAYMENT_AMOUNT
    )

    if payment_status == "Paid":

        amount_paid = amount_due

    elif payment_status == "Partial":

        amount_paid = round(
            amount_due *
            random.uniform(0.30, 0.80),
            2
        )

    else:

        amount_paid = 0

    payment_date = due_date + timedelta(
        days=random.randint(-5, 90)
    )

    repayments.append([
        f"RP{i:06}",
        loan_id,
        due_date,
        payment_date,
        amount_due,
        amount_paid,
        payment_status
    ])

repayment_df = pd.DataFrame(
    repayments,
    columns=[
        "Repayment_ID",
        "Loan_ID",
        "Due_Date",
        "Payment_Date",
        "Amount_Due",
        "Amount_Paid",
        "Payment_Status"
    ]
)

print("✅ Repayment_History Created")

# ==================================================
# ADD DATA QUALITY ISSUES
# ==================================================

print("✅ Injecting Data Quality Issues")

# Missing Ages

for idx in random.sample(
        range(len(customer_df)), 10):
    customer_df.loc[idx, "Age"] = np.nan

# Missing Income

for idx in random.sample(
        range(len(customer_df)), 10):
    customer_df.loc[idx, "Monthly_Income"] = np.nan

# Missing Cities

for idx in random.sample(
        range(len(customer_df)), 10):
    customer_df.loc[idx, "City"] = np.nan

# Duplicate Customers

duplicate_rows = customer_df.sample(
    10,
    random_state=42
)

customer_df = pd.concat(
    [customer_df, duplicate_rows],
    ignore_index=True
)

# Invalid Age Records

customer_df.loc[0, "Age"] = 5
customer_df.loc[1, "Age"] = 120

# Negative Income

customer_df.loc[2, "Monthly_Income"] = -5000

# Employment Type Variations

customer_df.loc[
    3,
    "Employment_Type"
] = "self employed"

customer_df.loc[
    4,
    "Employment_Type"
] = "SELF EMPLOYED"

# Loan Status Variations

loan_df.loc[
    0,
    "Loan_Status"
] = "approved"

loan_df.loc[
    1,
    "Loan_Status"
] = "APPROVED"

loan_df.loc[
    2,
    "Loan_Status"
] = "Apprvd"

# Different Date Formats

repayment_df.loc[
    0,
    "Due_Date"
] = "01-12-2025"

repayment_df.loc[
    1,
    "Due_Date"
] = "2025/12/01"

repayment_df.loc[
    2,
    "Due_Date"
] = "01-Dec-2025"

print("✅ Data Quality Issues Added")

# ==================================================
# RUN VALIDATION
# ==================================================

print("\nRunning Validation Checks...\n")

run_all_validations(
    customer_df,
    loan_df,
    repayment_df,
    branch_df
)

# ==================================================
# EXPORT TO EXCEL
# ==================================================

print("\nExporting Excel Workbook...")

with pd.ExcelWriter(
        RAW_FILE_PATH,
        engine="openpyxl"
) as writer:

    customer_df.to_excel(
        writer,
        sheet_name=CUSTOMER_SHEET,
        index=False
    )

    loan_df.to_excel(
        writer,
        sheet_name=LOAN_SHEET,
        index=False
    )

    repayment_df.to_excel(
        writer,
        sheet_name=REPAYMENT_SHEET,
        index=False
    )

    branch_df.to_excel(
        writer,
        sheet_name=BRANCH_SHEET,
        index=False
    )

# ==================================================
# COMPLETION MESSAGE
# ==================================================

print("\n" + "=" * 60)
print("✅ DATASET GENERATED SUCCESSFULLY")
print("=" * 60)

print(f"""
Excel File Created:
{RAW_FILE_PATH}

Sheets Created:
1. Customer_Details
2. Loan_Applications
3. Repayment_History
4. Branch_Details

Records Summary:
Branches     : {len(branch_df)}
Customers    : {len(customer_df)}
Loans        : {len(loan_df)}
Repayments   : {len(repayment_df)}
""")