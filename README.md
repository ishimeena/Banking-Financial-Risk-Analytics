# Banking Financial Risk Analytics

## Project Overview

Banking Financial Risk Analytics is an end-to-end data analytics project designed to analyze customer loan behavior, repayment performance, financial risk, and branch-level banking operations.

The project simulates a real-world banking environment by generating banking datasets, performing data cleaning and risk analysis, and building interactive Power BI dashboards for decision-making.

---

## Business Problem

Banks face challenges in:

- Identifying high-risk customers
- Monitoring loan performance
- Tracking repayment behavior
- Managing outstanding balances
- Evaluating branch performance

This project provides analytical insights to help banking management make data-driven decisions.

---

## Project Objectives

- Generate realistic banking datasets using Python
- Perform data cleaning and validation
- Analyze loan portfolios
- Assess repayment behavior
- Identify risk categories
- Create interactive Power BI dashboards
- Generate business insights for management

---

# Project Architecture

Customer Details
↓
Loan Applications
↓
Repayment History

Branch Details
↓
Customer Details

---

## Technology Stack

### Programming

- Python
- Pandas
- NumPy
- Faker
- OpenPyXL

### Data Analysis

- Microsoft Excel
- Power Query

### Visualization

- Microsoft Power BI
- DAX

### Version Control

- Git
- GitHub

---

# Dataset Structure

## Branch_Details

| Column |
|----------|
| Branch_ID |
| Branch_Name |
| City |
| Region |

---

## Customer_Details

| Column |
|----------|
| Customer_ID |
| Customer_Name |
| Age |
| Employment_Type |
| Monthly_Income |
| City |
| Branch_ID |

---

## Loan_Applications

| Column |
|----------|
| Loan_ID |
| Customer_ID |
| Loan_Type |
| Loan_Amount |
| Interest_Rate |
| Loan_Tenure_Months |
| EMI_Amount |
| Application_Date |
| Loan_Status |
| Branch_ID |

---

## Repayment_History

| Column |
|----------|
| Repayment_ID |
| Loan_ID |
| Due_Date |
| Payment_Date |
| Amount_Due |
| Amount_Paid |
| Payment_Status |
| Outstanding_Amount |
| Overdue_Days |
| Risk_Category |

---

# Data Quality Issues Introduced

The raw dataset intentionally contains:

- Missing values
- Duplicate records
- Invalid ages
- Negative income values
- Inconsistent loan statuses
- Inconsistent employment types
- Different date formats

These issues were introduced to simulate real-world banking data challenges.

---

# Data Cleaning Activities

Performed in Microsoft Excel:

- Duplicate removal
- Missing value treatment
- Data validation
- Status standardization
- Employment type standardization
- Overdue calculation
- Outstanding amount calculation
- Risk categorization

---

# Risk Classification Logic

| Overdue Days | Risk Category |
|-------------|--------------|
| <= 0 | Low Risk |
| 1 - 30 | Medium Risk |
| 31 - 60 | High Risk |
| > 60 | Critical Risk |

---

# Power BI Dashboard Pages

## 1. Executive Financial Overview

KPIs:

- Total Customers
- Total Loans
- Total Loan Amount
- Repaid Amount
- Outstanding Amount

Visuals:

- Loan Status Distribution
- Loan Trend Analysis
- Branch Performance

---

## 2. Loan Portfolio Analysis

Visuals:

- Loan Type Analysis
- City-wise Loan Distribution
- Employment Type Analysis
- Portfolio Matrix

---

## 3. Repayment & Risk Analysis

Visuals:

- Risk Distribution
- Outstanding Amount by Branch
- Monthly Repayment Trend
- Overdue Accounts by Loan Type

---

## 4. Business Insights

Key Performance Insights:

- Highest performing branch
- Most profitable loan type
- Highest outstanding branch
- Most risky loan category
- Repayment performance trends

---

# Key DAX Measures

```DAX
Total Customers =
DISTINCTCOUNT(Customer_Details[Customer_ID])

Total Loans =
COUNT(Loan_Applications[Loan_ID])

Total Loan Amount =
SUM(Loan_Applications[Loan_Amount])

Outstanding Amount =
SUM(Repayment_History[Amount_Due]) -
SUM(Repayment_History[Amount_Paid])
```

---

# Project Folder Structure

```text
Banking-Financial-Risk-Analytics
│
├── python
│   ├── config.py
│   ├── validation.py
│   ├── data_dictionary.py
│   └── generate_banking_data.py
│
├── data
│   ├── raw
│   └── processed
│
├── powerbi
│   └── Banking_Risk_Dashboard.pbix
│
├── documentation
│
├── screenshots
│
├── README.md
├── requirements.txt
└── .gitignore
```

---

# Expected Business Outcomes

The solution helps banking institutions:

- Monitor repayment performance
- Identify risky customers
- Evaluate loan portfolios
- Reduce credit risk
- Improve branch-level decision making
- Increase operational efficiency

---

# Author

Kanishtha Meena

Banking Financial Risk Analytics Capstone Project