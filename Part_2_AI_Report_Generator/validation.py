import pandas as pd

REQUIRED_COLUMNS = {
    "Customer_Details": [
        "Customer_ID",
        "Branch_ID"
    ],

    "Loan_Applications": [
        "Loan_ID",
        "Customer_ID",
        "Loan_Amount",
        "Loan_Status",
        "Branch_ID"
    ],

    "Repayment_History": [
        "Repayment_ID",
        "Loan_ID",
        "Amount_Due",
        "Amount_Paid",
        "Payment_Status"
    ],

    "Branch_Details": [
        "Branch_ID",
        "Branch_Name"
    ]
}


def load_and_validate_workbook(uploaded_file):

    workbook = pd.ExcelFile(uploaded_file)

    missing_sheets = [
        sheet
        for sheet in REQUIRED_COLUMNS
        if sheet not in workbook.sheet_names
    ]

    if missing_sheets:
        raise ValueError(
            f"Missing Sheets: {missing_sheets}"
        )

    data = {}

    for sheet_name, required_cols in REQUIRED_COLUMNS.items():

        df = pd.read_excel(
            uploaded_file,
            sheet_name=sheet_name
        )

        missing_cols = [
            col
            for col in required_cols
            if col not in df.columns
        ]

        if missing_cols:

            raise ValueError(
                f"{sheet_name} missing columns: "
                f"{missing_cols}"
            )

        data[sheet_name] = df

    return data