import pandas as pd
import streamlit as st

from ai_report import generate_executive_summary
from analysis import calculate_kpis
from insights import generate_insights
from report_builder import create_pdf_report, create_report
from validation import load_and_validate_workbook


def stringify_date_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Convert columns containing 'Date' in their name to strings for safe display."""
    df = df.copy()
    for col in df.columns:
        if "Date" in col:
            df[col] = df[col].astype(str)
    return df


def render_dataframe(df: pd.DataFrame) -> None:
    """Render a dataframe with compatibility across Streamlit versions."""
    try:
        st.dataframe(df, hide_index=True, width="stretch")
    except TypeError:
        st.dataframe(df, hide_index=True, use_container_width=True)


def answer_question(question: str, kpis: dict) -> tuple[str, str]:
    """Return (level, message) for simple keyword Q&A over KPIs."""
    q = question.strip().lower()

    if "customer" in q:
        return "success", f"Total Customers: {kpis.get('Total Customers', 0):,}"
    if "loan" in q:
        return "success", f"Total Loans: {kpis.get('Total Loans', 0):,}"
    if "repayment" in q or "received" in q:
        return "success", f"Repayments Received: ₹{kpis.get('Repayments Received', 0):,.0f}"
    if "outstanding" in q:
        return "success", f"Outstanding Amount: ₹{kpis.get('Outstanding Amount', 0):,.0f}"
    if "overdue" in q:
        return "success", f"Overdue Accounts: {kpis.get('Overdue Accounts', 0):,}"

    return "info", "Information not available."


st.set_page_config(
    page_title="Banking Financial Risk Analytics",
    page_icon="🏦",
    layout="wide",
)

st.title("🏦 Banking Financial Risk Analytics")
st.write("Upload Banking_Risk_Analysis_Final.xlsx to perform analytics and AI reporting.")

uploaded_file = st.file_uploader("Upload Excel Workbook", type=["xlsx"])

if uploaded_file is not None:
    try:
        # ======================
        # LOAD & VALIDATE DATA
        # ======================
        data = load_and_validate_workbook(uploaded_file)
        if not isinstance(data, dict) or not data:
            st.error("❌ Workbook validation returned no sheet data.")
            st.stop()

        st.success("✅ Workbook Validation Successful")

        customer_df = data.get("Customer_Details", pd.DataFrame()).copy()
        loan_df = stringify_date_columns(data.get("Loan_Applications", pd.DataFrame()))
        repayment_df = stringify_date_columns(data.get("Repayment_History", pd.DataFrame()))
        branch_df = data.get("Branch_Details", pd.DataFrame()).copy()

        # ======================
        # KPI CALCULATIONS
        # ======================
        kpis = calculate_kpis(data) or {}

        st.markdown("---")
        st.subheader("📊 Financial Summary")

        row1_col1, row1_col2, row1_col3 = st.columns(3)
        row1_col1.metric("Total Customers", f"{kpis.get('Total Customers', 0):,}")
        row1_col2.metric("Total Loans", f"{kpis.get('Total Loans', 0):,}")
        row1_col3.metric("Total Loan Amount", f"₹{kpis.get('Total Loan Amount', 0):,.0f}")

        row2_col1, row2_col2, row2_col3 = st.columns(3)
        row2_col1.metric("Repayments Received", f"₹{kpis.get('Repayments Received', 0):,.0f}")
        row2_col2.metric("Outstanding Amount", f"₹{kpis.get('Outstanding Amount', 0):,.0f}")
        row2_col3.metric("Overdue Accounts", f"{kpis.get('Overdue Accounts', 0):,}")

        # ======================
        # AI EXECUTIVE SUMMARY
        # ======================
        st.markdown("---")
        st.subheader("🤖 AI Executive Summary")
        summary = ""
        try:
            summary = generate_executive_summary(kpis) or ""
            st.info(summary if summary else "Summary not available.")
        except Exception as ai_err:
            st.warning(f"Could not generate AI executive summary: {ai_err}")

        # ======================
        # NATURAL LANGUAGE Q&A
        # ======================
        st.markdown("---")
        st.subheader("❓ Ask About The Data")
        question = st.text_input(
            "Ask a business question",
            placeholder="e.g., How many overdue accounts or total customers are there?",
        )
        if question and question.strip():
            level, message = answer_question(question, kpis)
            if level == "success":
                st.success(message)
            else:
                st.info(message)

        # ======================
        # RISK DISTRIBUTION
        # ======================
        if not repayment_df.empty and "Risk_Category" in repayment_df.columns:
            st.markdown("---")
            st.subheader("⚠️ Risk Distribution")
            risk_counts = repayment_df["Risk_Category"].value_counts(dropna=False)
            st.bar_chart(risk_counts)

            risk_table = risk_counts.reset_index()
            risk_table.columns = ["Risk Category", "Count"]
            render_dataframe(risk_table)

        # ======================
        # LOAN STATUS & TYPE
        # ======================
        if not loan_df.empty and "Loan_Status" in loan_df.columns:
            st.markdown("---")
            st.subheader("📈 Loan Status Analysis")
            st.bar_chart(loan_df["Loan_Status"].value_counts(dropna=False))

        if not loan_df.empty and "Loan_Type" in loan_df.columns:
            st.markdown("---")
            st.subheader("🏦 Loan Type Analysis")
            st.bar_chart(loan_df["Loan_Type"].value_counts(dropna=False))

        # ======================
        # REPAYMENT STATUS
        # ======================
        if not repayment_df.empty and "Repayment_Classification" in repayment_df.columns:
            st.markdown("---")
            st.subheader("💰 Repayment Analysis")
            st.bar_chart(repayment_df["Repayment_Classification"].value_counts(dropna=False))

        # ======================
        # BRANCH ANALYSIS
        # ======================
        if not loan_df.empty and {"Branch_ID", "Loan_ID", "Loan_Amount"}.issubset(loan_df.columns):
            st.markdown("---")
            st.subheader("🏢 Branch Performance")

            branch_loans = loan_df.copy()
            branch_loans["Loan_Amount"] = pd.to_numeric(
                branch_loans["Loan_Amount"], errors="coerce"
            ).fillna(0)

            branch_summary = (
                branch_loans.groupby("Branch_ID", as_index=False)
                .agg(
                    Total_Loans=("Loan_ID", "count"),
                    Total_Loan_Amount=("Loan_Amount", "sum"),
                )
            )
            render_dataframe(branch_summary)

        # ======================
        # INSIGHTS & REPORT DOWNLOADS
        # ======================
        st.markdown("---")
        st.subheader("📌 Insights & Recommendations")
        insights = []
        try:
            insights = generate_insights(kpis) or []
            if insights:
                for insight in insights:
                    st.write("✅", insight)
            else:
                st.info("No insights generated.")
        except Exception as insight_err:
            st.warning(f"Could not generate insights: {insight_err}")

        st.markdown("---")
        st.subheader("📥 Download Report")
        dl_col1, dl_col2 = st.columns(2)

        with dl_col1:
            try:
                docx_bytes = create_report(
                    kpis=kpis,
                    summary=summary,
                    insights=insights,
                    loan_df=loan_df,
                    repayment_df=repayment_df,
                )
                st.download_button(
                    label="Download Word Report (.docx)",
                    data=docx_bytes,
                    file_name="Financial_Report.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
            except Exception as docx_err:
                st.warning(f"Could not build Word report: {docx_err}")

        with dl_col2:
            try:
                pdf_bytes = create_pdf_report(
                    kpis=kpis,
                    summary=summary,
                    insights=insights,
                    loan_df=loan_df,
                    repayment_df=repayment_df,
                )
                st.download_button(
                    label="Download PDF Report (.pdf)",
                    data=pdf_bytes,
                    file_name="Financial_Report.pdf",
                    mime="application/pdf",
                )
            except Exception as pdf_err:
                st.warning(f"Could not build PDF report: {pdf_err}")

        # ======================
        # DATASET PREVIEW
        # ======================
        st.markdown("---")
        st.subheader("📄 Dataset Preview")
        sheet_names = list(data.keys())
        if sheet_names:
            selected_sheet = st.selectbox("Select Sheet", sheet_names)
            preview_df = stringify_date_columns(data[selected_sheet])
            render_dataframe(preview_df)

    except Exception as e:
        st.error(f"❌ Error: {e}")
        st.exception(e)