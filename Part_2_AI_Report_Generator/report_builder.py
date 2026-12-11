from datetime import datetime
from io import BytesIO

import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    HRFlowable,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)


def _format_currency(value: float) -> str:
    """Format numeric amounts cleanly as Rs. X,XXX."""
    num = pd.to_numeric(value, errors="coerce")
    if pd.isna(num):
        num = 0.0
    return f"Rs. {float(num):,.0f}"


def _format_int(value: float) -> str:
    """Format integer counts cleanly with commas."""
    num = pd.to_numeric(value, errors="coerce")
    if pd.isna(num):
        num = 0
    return f"{int(round(float(num))):,}"


def _build_kpi_rows(kpis: dict) -> list[list[str]]:
    """Build KPI rows including derived ratios when possible."""
    kpis = kpis or {}
    total_customers = float(pd.to_numeric(kpis.get("Total Customers", 0), errors="coerce") or 0)
    total_loans = float(pd.to_numeric(kpis.get("Total Loans", 0), errors="coerce") or 0)
    total_loan_amt = float(pd.to_numeric(kpis.get("Total Loan Amount", 0), errors="coerce") or 0)
    repayments_recv = float(pd.to_numeric(kpis.get("Repayments Received", 0), errors="coerce") or 0)
    outstanding_amt = float(pd.to_numeric(kpis.get("Outstanding Amount", 0), errors="coerce") or 0)
    overdue_accts = float(pd.to_numeric(kpis.get("Overdue Accounts", 0), errors="coerce") or 0)

    collection_rate = (repayments_recv / total_loan_amt * 100) if total_loan_amt > 0 else 0.0
    overdue_rate = (overdue_accts / total_loans * 100) if total_loans > 0 else 0.0

    return [
        ["Metric", "Value"],
        ["Total Customers", _format_int(total_customers)],
        ["Total Loans", _format_int(total_loans)],
        ["Total Loan Amount", _format_currency(total_loan_amt)],
        ["Repayments Received", _format_currency(repayments_recv)],
        ["Outstanding Amount", _format_currency(outstanding_amt)],
        ["Overdue Accounts", _format_int(overdue_accts)],
        ["Repayment Collection Rate", f"{collection_rate:.1f}%"],
        ["Overdue Account Rate", f"{overdue_rate:.1f}%"],
    ]


def _value_counts_table(
    df: pd.DataFrame | None,
    column: str,
    category_label: str,
    count_label: str = "Count",
) -> list[list[str]]:
    """Convert a DataFrame column value counts into a formatted table with share %."""
    if df is None or df.empty or column not in df.columns:
        return []

    counts = df[column].fillna("Unspecified").astype(str).value_counts()
    total = int(counts.sum())
    if total == 0:
        return []

    rows = [[category_label, count_label, "Share (%)"]]
    for cat, cnt in counts.items():
        pct = (cnt / total) * 100
        rows.append([cat, f"{cnt:,}", f"{pct:.1f}%"])
    rows.append(["Total", f"{total:,}", "100.0%"])
    return rows


def _branch_performance_table(loan_df: pd.DataFrame | None) -> list[list[str]]:
    """Build branch-level loan count, total amount, average loan size, and share."""
    if loan_df is None or loan_df.empty:
        return []

    required = {"Branch_ID", "Loan_ID", "Loan_Amount"}
    if not required.issubset(loan_df.columns):
        return []

    df = loan_df.copy()
    df["Loan_Amount_Num"] = pd.to_numeric(df["Loan_Amount"], errors="coerce").fillna(0.0)

    grouped = (
        df.groupby("Branch_ID", as_index=False)
        .agg(
            Total_Loans=("Loan_ID", "count"),
            Total_Loan_Amount=("Loan_Amount_Num", "sum"),
            Avg_Loan_Size=("Loan_Amount_Num", "mean"),
        )
        .sort_values(by="Total_Loan_Amount", ascending=False)
    )

    grand_total_amt = float(grouped["Total_Loan_Amount"].sum())
    grand_total_loans = int(grouped["Total_Loans"].sum())

    rows = [["Branch ID", "Total Loans", "Total Loan Amount", "Avg Loan Size", "Portfolio Share"]]
    for _, r in grouped.iterrows():
        amt = float(r["Total_Loan_Amount"])
        share = (amt / grand_total_amt * 100) if grand_total_amt > 0 else 0.0
        rows.append(
            [
                str(r["Branch_ID"]),
                f"{int(r['Total_Loans']):,}",
                _format_currency(amt),
                _format_currency(float(r["Avg_Loan_Size"])),
                f"{share:.1f}%",
            ]
        )

    avg_overall = (grand_total_amt / grand_total_loans) if grand_total_loans > 0 else 0.0
    rows.append(
        [
            "Total",
            f"{grand_total_loans:,}",
            _format_currency(grand_total_amt),
            _format_currency(avg_overall),
            "100.0%",
        ]
    )
    return rows


def _collect_performance_sections(
    loan_df: pd.DataFrame | None,
    repayment_df: pd.DataFrame | None,
) -> list[tuple[str, list[list[str]]]]:
    """Gather all available performance and distribution tables."""
    sections: list[tuple[str, list[list[str]]]] = []

    risk_tbl = _value_counts_table(repayment_df, "Risk_Category", "Risk Category", "Accounts")
    if risk_tbl:
        sections.append(("Risk Category Distribution", risk_tbl))

    loan_status_tbl = _value_counts_table(loan_df, "Loan_Status", "Loan Status", "Loans")
    if loan_status_tbl:
        sections.append(("Loan Status Performance", loan_status_tbl))

    loan_type_tbl = _value_counts_table(loan_df, "Loan_Type", "Loan Type", "Loans")
    if loan_type_tbl:
        sections.append(("Loan Type Performance", loan_type_tbl))

    repay_class_tbl = _value_counts_table(
        repayment_df, "Repayment_Classification", "Repayment Classification", "Records"
    )
    if repay_class_tbl:
        sections.append(("Repayment Classification Performance", repay_class_tbl))

    branch_tbl = _branch_performance_table(loan_df)
    if branch_tbl:
        sections.append(("Branch Performance Breakdown", branch_tbl))

    return sections


# ==============================================================================
# WORD (.DOCX) HELPERS
# ==============================================================================
def _set_cell_background(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top: int = 90, bottom: int = 90, left: int = 130, right: int = 130) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _add_page_number_to_run(run) -> None:
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def _add_docx_section_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True

    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="8" w:space="3" w:color="1B365D"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)

    run = p.add_run(title)
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(13)
    run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)


def _add_docx_styled_table(doc: Document, matrix: list[list[str]], has_total_row: bool = False) -> None:
    if not matrix:
        return

    table = doc.add_table(rows=len(matrix), cols=len(matrix[0]))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="1B365D"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)

    for r_idx, row_data in enumerate(matrix):
        row = table.rows[r_idx]
        is_header = r_idx == 0
        is_total = has_total_row and (r_idx == len(matrix) - 1)

        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        if is_header:
            trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

        for c_idx, val in enumerate(row_data):
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(cell)

            if is_header:
                _set_cell_background(cell, "1B365D")
            elif is_total:
                _set_cell_background(cell, "E2E8F0")
            elif r_idx % 2 == 0:
                _set_cell_background(cell, "F8FAFC")

            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            if c_idx > 0:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

            run = p.add_run(str(val))
            run.font.name = "Calibri"
            run.font.size = Pt(10)
            if is_header:
                run.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            elif is_total:
                run.bold = True
                run.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
            else:
                run.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(6)


def create_report(
    kpis: dict,
    summary: str | None = None,
    insights: list[str] | None = None,
    loan_df: pd.DataFrame | None = None,
    repayment_df: pd.DataFrame | None = None,
    save_to_disk: bool = False,
) -> bytes:
    """Create a professional Word (.docx) report with full portfolio performance."""
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

        footer = section.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        fr1 = fp.add_run("Banking Financial Risk Analytics  |  Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(9)
        fr1.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
        fr_pg = fp.add_run()
        fr_pg.font.name = "Calibri"
        fr_pg.font.size = Pt(9)
        fr_pg.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
        _add_page_number_to_run(fr_pg)

    # Title Banner
    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_before = Pt(0)
    title_p.paragraph_format.space_after = Pt(2)
    title_run = title_p.add_run("BANKING FINANCIAL RISK & PORTFOLIO REPORT")
    title_run.bold = True
    title_run.font.name = "Calibri"
    title_run.font.size = Pt(18)
    title_run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    meta_p = doc.add_paragraph()
    meta_p.paragraph_format.space_before = Pt(0)
    meta_p.paragraph_format.space_after = Pt(10)
    generated_at = datetime.now().strftime("%d %b %Y, %I:%M %p")
    meta_run = meta_p.add_run(f"Generated on: {generated_at}  |  Confidential — Internal Risk & Finance")
    meta_run.font.name = "Calibri"
    meta_run.font.size = Pt(9.5)
    meta_run.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)

    # 1. Executive KPIs
    _add_docx_section_heading(doc, "1. Executive Financial Summary")
    _add_docx_styled_table(doc, _build_kpi_rows(kpis), has_total_row=False)

    # 2. AI Executive Summary (Callout Box)
    _add_docx_section_heading(doc, "2. AI Executive Summary")
    callout_tbl = doc.add_table(rows=1, cols=1)
    callout_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_cell = callout_tbl.cell(0, 0)
    _set_cell_background(c_cell, "F1F5F9")
    _set_cell_margins(c_cell, top=120, bottom=120, left=180, right=160)
    c_cell._tc.get_or_add_tcPr().append(
        parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:left w:val="single" w:sz="24" w:space="0" w:color="1B365D"/>'
            f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
            f"</w:tcBorders>"
        )
    )
    cp = c_cell.paragraphs[0]
    cp.paragraph_format.line_spacing = 1.15
    crun = cp.add_run(summary.strip() if summary and summary.strip() else "AI summary not available.")
    crun.font.name = "Calibri"
    crun.font.size = Pt(10.5)
    crun.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    # 3. All Performance & Distribution Breakdowns
    perf_sections = _collect_performance_sections(loan_df, repayment_df)
    section_num = 3
    for sec_title, sec_matrix in perf_sections:
        _add_docx_section_heading(doc, f"{section_num}. {sec_title}")
        _add_docx_styled_table(doc, sec_matrix, has_total_row=True)
        section_num += 1

    # 4. Insights & Recommendations
    _add_docx_section_heading(doc, f"{section_num}. Insights & Recommendations")
    clean_insights = [str(item).strip() for item in (insights or []) if str(item).strip()]
    if clean_insights:
        for item in clean_insights:
            bp = doc.add_paragraph(style="List Bullet")
            bp.paragraph_format.space_before = Pt(2)
            bp.paragraph_format.space_after = Pt(4)
            brun = bp.add_run(item)
            brun.font.name = "Calibri"
            brun.font.size = Pt(10.5)
            brun.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
    else:
        np_p = doc.add_paragraph("No insights generated.")
        np_p.runs[0].font.name = "Calibri"

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    docx_bytes = buffer.getvalue()

    if save_to_disk:
        with open("Financial_Report.docx", "wb") as f:
            f.write(docx_bytes)

    return docx_bytes


# ==============================================================================
# PDF (.PDF) REPORT BUILDER
# ==============================================================================
def _pdf_table_style(has_total_row: bool = False) -> TableStyle:
    cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 9.5),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 9),
        ("TEXTCOLOR", (0, 1), (-1, -1), colors.HexColor("#1E293B")),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("ALIGN", (0, 0), (0, -1), "LEFT"),
        ("LINEBELOW", (0, 0), (-1, 0), 1.0, colors.HexColor("#1B365D")),
        ("LINEBELOW", (0, 1), (-1, -2), 0.4, colors.HexColor("#E2E8F0")),
        ("LINEBELOW", (0, -1), (-1, -1), 1.0, colors.HexColor("#1B365D")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2 if has_total_row else -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]
    if has_total_row:
        cmds.extend(
            [
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E2E8F0")),
                ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
            ]
        )
    return TableStyle(cmds)


def create_pdf_report(
    kpis: dict,
    summary: str | None = None,
    insights: list[str] | None = None,
    loan_df: pd.DataFrame | None = None,
    repayment_df: pd.DataFrame | None = None,
    save_to_disk: bool = False,
) -> bytes:
    """Create a professional PDF (.pdf) report with full portfolio performance."""
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=letter,
        leftMargin=0.65 * inch,
        rightMargin=0.65 * inch,
        topMargin=0.7 * inch,
        bottomMargin=0.7 * inch,
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=16,
        leading=20,
        textColor=colors.HexColor("#1B365D"),
        alignment=0,
        spaceAfter=4,
    )
    meta_style = ParagraphStyle(
        "ReportMeta",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8.5,
        textColor=colors.HexColor("#64748B"),
        spaceAfter=10,
    )
    h1_style = ParagraphStyle(
        "SectionHeading",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=15,
        textColor=colors.HexColor("#1B365D"),
        spaceBefore=12,
        spaceAfter=6,
    )
    body_style = ParagraphStyle(
        "BodyCopy",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9.5,
        leading=13.5,
        textColor=colors.HexColor("#1E293B"),
    )

    story = [
        Paragraph("BANKING FINANCIAL RISK & PORTFOLIO REPORT", title_style),
        Paragraph(
            f"Generated on: {datetime.now().strftime('%d %b %Y, %I:%M %p')}  |  Confidential — Internal Risk & Finance",
            meta_style,
        ),
        HRFlowable(width="100%", thickness=1.2, color=colors.HexColor("#1B365D"), spaceAfter=10),
    ]

    # 1. KPIs
    story.append(Paragraph("1. Executive Financial Summary", h1_style))
    kpi_tbl = Table(_build_kpi_rows(kpis), colWidths=[3.4 * inch, 3.8 * inch])
    kpi_tbl.setStyle(_pdf_table_style(has_total_row=False))
    story.append(kpi_tbl)
    story.append(Spacer(1, 8))

    # 2. AI Executive Summary
    story.append(Paragraph("2. AI Executive Summary", h1_style))
    summary_safe = (
        (summary.strip() if summary and summary.strip() else "AI summary not available.")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )
    box_tbl = Table([[Paragraph(summary_safe, body_style)]], colWidths=[7.2 * inch])
    box_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F1F5F9")),
                ("LINEBEFORE", (0, 0), (0, -1), 3.0, colors.HexColor("#1B365D")),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
            ]
        )
    )
    story.append(box_tbl)
    story.append(Spacer(1, 8))

    # 3. All Performance & Distribution Tables
    perf_sections = _collect_performance_sections(loan_df, repayment_df)
    sec_idx = 3
    for sec_title, sec_matrix in perf_sections:
        story.append(Paragraph(f"{sec_idx}. {sec_title}", h1_style))
        col_count = len(sec_matrix[0])
        col_w = (7.2 * inch) / col_count
        tbl = Table(sec_matrix, colWidths=[col_w] * col_count, repeatRows=1)
        tbl.setStyle(_pdf_table_style(has_total_row=True))
        story.append(tbl)
        story.append(Spacer(1, 8))
        sec_idx += 1

    # 4. Insights & Recommendations
    story.append(Paragraph(f"{sec_idx}. Insights & Recommendations", h1_style))
    clean_insights = [str(item).strip() for item in (insights or []) if str(item).strip()]
    if clean_insights:
        for item in clean_insights:
            safe_item = (
                item.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )
            story.append(Paragraph(f"• {safe_item}", body_style))
            story.append(Spacer(1, 4))
    else:
        story.append(Paragraph("No insights generated.", body_style))

    doc.build(story)
    pdf_bytes = buffer.getvalue()
    buffer.close()

    if save_to_disk:
        with open("Financial_Report.pdf", "wb") as f:
            f.write(pdf_bytes)

    return pdf_bytes