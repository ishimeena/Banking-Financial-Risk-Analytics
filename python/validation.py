"""
==================================================
BANKING FINANCIAL RISK ANALYTICS
Validation Module
==================================================
"""

import pandas as pd

# ==================================================
# CUSTOMER VALIDATION
# ==================================================

def validate_customers(customer_df):
    """
    Validate customer dataset
    """

    print("\n" + "=" * 50)
    print("CUSTOMER VALIDATION REPORT")
    print("=" * 50)

    # Missing Values
    missing_values = customer_df.isnull().sum()

    print("\nMissing Values:")
    print(missing_values)

    # Duplicate Records
    duplicate_records = customer_df.duplicated().sum()

    print(f"\nDuplicate Records: {duplicate_records}")

    # Invalid Age
    invalid_age = customer_df[
        (customer_df["Age"] < 18)
        | (customer_df["Age"] > 70)
    ]

    print(
        f"Invalid Age Records: {len(invalid_age)}"
    )

    # Negative Income
    negative_income = customer_df[
        customer_df["Monthly_Income"] < 0
    ]

    print(
        f"Negative Income Records: {len(negative_income)}"
    )

# ==================================================
# LOAN VALIDATION
# ==================================================

def validate_loans(loan_df):
    """
    Validate loan dataset
    """

    print("\n" + "=" * 50)
    print("LOAN VALIDATION REPORT")
    print("=" * 50)

    missing_values = loan_df.isnull().sum()

    print("\nMissing Values:")
    print(missing_values)

    duplicate_records = loan_df.duplicated().sum()

    print(f"\nDuplicate Records: {duplicate_records}")

    invalid_loans = loan_df[
        loan_df["Loan_Amount"] <= 0
    ]

    print(
        f"Invalid Loan Amount Records: {len(invalid_loans)}"
    )

# ==================================================
# REPAYMENT VALIDATION
# ==================================================

def validate_repayments(repayment_df):
    """
    Validate repayment dataset
    """

    print("\n" + "=" * 50)
    print("REPAYMENT VALIDATION REPORT")
    print("=" * 50)

    missing_values = repayment_df.isnull().sum()

    print("\nMissing Values:")
    print(missing_values)

    duplicate_records = repayment_df.duplicated().sum()

    print(
        f"\nDuplicate Records: {duplicate_records}"
    )

# ==================================================
# BRANCH VALIDATION
# ==================================================

def validate_branches(branch_df):
    """
    Validate branch dataset
    """

    print("\n" + "=" * 50)
    print("BRANCH VALIDATION REPORT")
    print("=" * 50)

    missing_values = branch_df.isnull().sum()

    print("\nMissing Values:")
    print(missing_values)

    duplicate_records = branch_df.duplicated().sum()

    print(
        f"\nDuplicate Records: {duplicate_records}"
    )

# ==================================================
# COMPLETE VALIDATION
# ==================================================

def run_all_validations(
    customer_df,
    loan_df,
    repayment_df,
    branch_df
):
    """
    Run all validations
    """

    validate_customers(customer_df)

    validate_loans(loan_df)

    validate_repayments(repayment_df)

    validate_branches(branch_df)

    print("\n" + "=" * 50)
    print("VALIDATION COMPLETED")
    print("=" * 50)