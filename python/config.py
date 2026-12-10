"""
==================================================
BANKING FINANCIAL RISK ANALYTICS
Configuration File
==================================================
"""

# ==================================================
# PROJECT INFORMATION
# ==================================================

PROJECT_NAME = "Banking Financial Risk Analytics"
PROJECT_VERSION = "1.0"

# ==================================================
# RECORD COUNTS
# ==================================================

NUM_BRANCHES = 20
NUM_CUSTOMERS = 500
NUM_LOANS = 700
NUM_REPAYMENTS = 3000

# ==================================================
# FILE PATHS
# ==================================================

RAW_FILE_PATH = "../data/raw/Banking_Risk_Analysis_Raw.xlsx"

FINAL_FILE_PATH = "../data/processed/Banking_Risk_Analysis_Final.xlsx"

# ==================================================
# BRANCH CONFIGURATION
# ==================================================

REGIONS = [
    "North",
    "South",
    "East",
    "West",
    "Central"
]

CITIES = [
    "Hyderabad",
    "Bengaluru",
    "Chennai",
    "Mumbai",
    "Delhi",
    "Pune",
    "Kolkata",
    "Ahmedabad",
    "Lucknow",
    "Jaipur"
]

# ==================================================
# CUSTOMER CONFIGURATION
# ==================================================

EMPLOYMENT_TYPES = [
    "Salaried",
    "Self Employed",
    "Business",
    "Government Employee",
    "Student"
]

MIN_AGE = 18
MAX_AGE = 65

MIN_INCOME = 15000
MAX_INCOME = 250000

# ==================================================
# LOAN CONFIGURATION
# ==================================================

LOAN_TYPES = [
    "Personal Loan",
    "Home Loan",
    "Vehicle Loan"
]

LOAN_STATUS = [
    "Approved",
    "Rejected",
    "Pending"
]

MIN_LOAN_AMOUNT = 50000
MAX_LOAN_AMOUNT = 5000000

MIN_INTEREST_RATE = 7.5
MAX_INTEREST_RATE = 18

TENURE_OPTIONS = [
    12,
    24,
    36,
    48,
    60,
    84,
    120,
    180,
    240
]

# ==================================================
# REPAYMENT CONFIGURATION
# ==================================================

PAYMENT_STATUS = [
    "Paid",
    "Partial",
    "Pending"
]

MIN_PAYMENT_AMOUNT = 5000
MAX_PAYMENT_AMOUNT = 50000

# ==================================================
# RISK CONFIGURATION
# ==================================================

LOW_RISK = "Low Risk"
MEDIUM_RISK = "Medium Risk"
HIGH_RISK = "High Risk"
CRITICAL_RISK = "Critical Risk"

# ==================================================
# POWER BI KPI NAMES
# ==================================================

KPI_TOTAL_CUSTOMERS = "Total Customers"
KPI_TOTAL_LOANS = "Total Loans"
KPI_TOTAL_LOAN_AMOUNT = "Total Loan Amount"
KPI_TOTAL_OUTSTANDING = "Total Outstanding"
KPI_HIGH_RISK_ACCOUNTS = "High Risk Accounts"

# ==================================================
# SHEET NAMES
# ==================================================

CUSTOMER_SHEET = "Customer_Details"
LOAN_SHEET = "Loan_Applications"
REPAYMENT_SHEET = "Repayment_History"
BRANCH_SHEET = "Branch_Details"