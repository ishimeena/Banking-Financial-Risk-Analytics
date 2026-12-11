def generate_executive_summary(kpis):

    summary = f"""
    Executive Summary

    The bank currently serves
    {kpis['Total Customers']} customers
    and manages
    {kpis['Total Loans']} loans.

    The total loan portfolio value is
    ₹{kpis['Total Loan Amount']:,.0f}.

    Repayments received amount to
    ₹{kpis['Repayments Received']:,.0f}.

    Outstanding repayments stand at
    ₹{kpis['Outstanding Amount']:,.0f}.

    The portfolio contains
    {kpis['Overdue Accounts']}
    overdue accounts that require monitoring.

    Management should prioritise
    high-risk accounts and overdue repayments.
    """

    return summary