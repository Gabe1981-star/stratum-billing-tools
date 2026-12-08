"""Generate the branded PDF user guide for the Stratum Billings Recon Tool."""
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.platypus import (
    BaseDocTemplate, PageTemplate, Frame, Paragraph, Spacer, Table, TableStyle,
    ListFlowable, ListItem, HRFlowable, KeepTogether, Flowable
)

import os, sys
_HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
    _HERE, "dist", "Stratum_Billings_Recon_Tool", "Stratum Billings Recon Tool - User Guide.pdf")

# ── Stratum brand palette (Billings → orange accent, dark-grey ink) ──────────
DARK_BLUE  = colors.HexColor("#3D3935")   # Stratum Dark Grey (ink / headers)
MID_BLUE   = colors.HexColor("#FF6A13")   # Stratum Orange (GAP 500 accent)
TEAL       = colors.HexColor("#005776")   # Stratum Teal
PALE_BLUE  = colors.HexColor("#FFF1E7")   # pale orange tint
LIGHT_BLUE = colors.HexColor("#E7E3DD")   # warm hairline
GREEN      = colors.HexColor("#D0E7C1")   # pastel light green  → MATCHED_OK
CYAN       = colors.HexColor("#C4E6F3")   # pastel cyan         → MATCHED_BY_ID
RED        = colors.HexColor("#FCD3C1")   # pastel red          → OVERPAID
ORANGE     = colors.HexColor("#FDD6BB")   # pastel orange       → WRONG_AMOUNT
YELLOW     = colors.HexColor("#FFF5C0")   # pastel yellow       → MISSING
LILAC      = colors.HexColor("#E3DDF0")   # pastel lilac        → CATCH_UP / PAID_IN_ARREARS
GREY       = colors.HexColor("#7C878E")   # Stratum Light Grey (secondary text)
PAPER      = colors.HexColor("#FBFAF8")   # warm paper

styles = getSampleStyleSheet()
H1 = ParagraphStyle('H1', parent=styles['Heading1'], textColor=DARK_BLUE,
                    fontName='Helvetica-Bold', fontSize=15, spaceBefore=14, spaceAfter=6)
H2 = ParagraphStyle('H2', parent=styles['Heading2'], textColor=MID_BLUE,
                    fontName='Helvetica-Bold', fontSize=11.5, spaceBefore=10, spaceAfter=4)
BODY = ParagraphStyle('BODY', parent=styles['Normal'], fontName='Helvetica',
                      fontSize=9.5, leading=14, spaceAfter=5, textColor=colors.HexColor("#222222"))
BULLET = ParagraphStyle('BULLET', parent=BODY, leftIndent=4, spaceAfter=2)
SMALL = ParagraphStyle('SMALL', parent=BODY, fontSize=8, textColor=GREY)
CELL = ParagraphStyle('CELL', parent=BODY, fontSize=8.8, leading=12, spaceAfter=0)
CELLB = ParagraphStyle('CELLB', parent=CELL, fontName='Helvetica-Bold')
TITLE = ParagraphStyle('TITLE', parent=styles['Title'], textColor=colors.white,
                       fontName='Helvetica-Bold', fontSize=23, leading=27, alignment=TA_LEFT)
SUBTITLE = ParagraphStyle('SUBTITLE', parent=styles['Normal'],
                          textColor=colors.HexColor("#CFC9C2"),
                          fontName='Helvetica', fontSize=10.5, alignment=TA_LEFT)
BRANDLINE = ParagraphStyle('BRANDLINE', parent=styles['Normal'], textColor=colors.white,
                           fontName='Helvetica', fontSize=11, alignment=TA_LEFT)
TAB = ParagraphStyle('TAB', parent=styles['Normal'], textColor=colors.white,
                     fontName='Helvetica-Bold', fontSize=8.5, alignment=TA_CENTER)


class CircledPlus(Flowable):
    """The Stratum circled-plus brand mark (orange)."""
    def __init__(self, size=11, colour=MID_BLUE, lw=1.6):
        super().__init__()
        self.size = size; self.colour = colour; self.lw = lw
        self.width = size; self.height = size
    def draw(self):
        c = self.canv
        s = self.size; r = s / 2.0
        c.setStrokeColor(self.colour); c.setLineWidth(self.lw)
        c.circle(r, r, r - self.lw/2, stroke=1, fill=0)
        c.setLineWidth(self.lw)
        arm = s * 0.30
        c.line(r - arm, r, r + arm, r)
        c.line(r, r - arm, r, r + arm)


def header_footer(canvas, doc):
    canvas.saveState()
    w, h = A4
    # Footer line + text
    canvas.setStrokeColor(LIGHT_BLUE)
    canvas.setLineWidth(0.5)
    canvas.line(20*mm, 14*mm, w-20*mm, 14*mm)
    canvas.setFont('Helvetica', 7.5)
    canvas.setFillColor(GREY)
    canvas.drawString(20*mm, 9*mm, "Stratum Benefits (Pty) Ltd  |  Confidential")
    canvas.drawRightString(w-20*mm, 9*mm, "Stratum Billings Recon Tool — User Guide")
    canvas.drawCentredString(w/2, 9*mm, f"Page {doc.page}")
    canvas.restoreState()


def chip(text, bg):
    t = Table([[Paragraph(text, CELLB)]], colWidths=[34*mm])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,-1), bg),
        ('BOX', (0,0), (-1,-1), 0.5, colors.white),
        ('TOPPADDING',(0,0),(-1,-1),3),('BOTTOMPADDING',(0,0),(-1,-1),3),
        ('LEFTPADDING',(0,0),(-1,-1),6),('RIGHTPADDING',(0,0),(-1,-1),6),
    ]))
    return t


def info_table(rows, col_widths, header=True, header_bg=DARK_BLUE):
    data = []
    for r in rows:
        data.append([Paragraph(str(c), CELL) for c in r])
    t = Table(data, colWidths=col_widths, repeatRows=1 if header else 0)
    ts = [
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('GRID', (0,0), (-1,-1), 0.5, LIGHT_BLUE),
        ('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4),
        ('LEFTPADDING',(0,0),(-1,-1),6),('RIGHTPADDING',(0,0),(-1,-1),6),
        ('ROWBACKGROUNDS',(0, 1 if header else 0),(-1,-1),[colors.white, PALE_BLUE]),
    ]
    if header:
        ts += [('BACKGROUND',(0,0),(-1,0),header_bg),
               ('TEXTCOLOR',(0,0),(-1,0),colors.white),
               ('FONTNAME',(0,0),(-1,0),'Helvetica-Bold')]
        data[0] = [Paragraph(f'<b>{c}</b>', ParagraphStyle('hc', parent=CELL, textColor=colors.white))
                   for c in rows[0]]
        t = Table(data, colWidths=col_widths, repeatRows=1)
    t.setStyle(TableStyle(ts))
    return t


def build():
    doc = BaseDocTemplate(OUT, pagesize=A4,
                          leftMargin=20*mm, rightMargin=20*mm,
                          topMargin=18*mm, bottomMargin=18*mm)
    frame = Frame(doc.leftMargin, doc.bottomMargin,
                  doc.width, doc.height, id='main')
    doc.addPageTemplates([PageTemplate(id='all', frames=[frame], onPage=header_footer)])

    S = []

    # ── Title banner (brand mark + orange accent + BILLINGS tab) ─────────────
    brand = Table([[CircledPlus(11), Paragraph("Stratum<b>Benefits</b>", BRANDLINE)]],
                  colWidths=[7*mm, 60*mm])
    brand.setStyle(TableStyle([
        ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
        ('LEFTPADDING',(0,0),(-1,-1),0),('RIGHTPADDING',(0,0),(0,0),3),
        ('TOPPADDING',(0,0),(-1,-1),0),('BOTTOMPADDING',(0,0),(-1,-1),0),
    ]))
    tab = Table([[Paragraph("BILLINGS", TAB)]], colWidths=[24*mm])
    tab.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,-1),MID_BLUE),
        ('TOPPADDING',(0,0),(-1,-1),3),('BOTTOMPADDING',(0,0),(-1,-1),3),
        ('LEFTPADDING',(0,0),(-1,-1),6),('RIGHTPADDING',(0,0),(-1,-1),6),
    ]))
    banner = Table([
        [brand],
        [Paragraph('EGS <font color="#FF6A13">Billings</font> Reconciliation', TITLE)],
        [Paragraph("User Guide &nbsp;&bull;&nbsp; month-by-month reconciliation", SUBTITLE)],
        [tab],
    ], colWidths=[doc.width])
    banner.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,-1),DARK_BLUE),
        ('LEFTPADDING',(0,0),(-1,-1),20),('RIGHTPADDING',(0,0),(-1,-1),20),
        ('TOPPADDING',(0,0),(0,0),18),('BOTTOMPADDING',(0,0),(0,0),10),
        ('TOPPADDING',(0,1),(0,1),0),('BOTTOMPADDING',(0,1),(0,1),3),
        ('TOPPADDING',(0,2),(0,2),0),('BOTTOMPADDING',(0,2),(0,2),14),
        ('TOPPADDING',(0,3),(0,3),0),('BOTTOMPADDING',(0,3),(0,3),18),
    ]))
    S.append(banner)
    S.append(Spacer(1, 12))

    # ── What it does ──────────────────────────────────────────────────────────
    S.append(Paragraph("What this tool does", H1))
    S.append(Paragraph(
        "This tool reconciles the <b>Stratum CRM member list</b> against the "
        "<b>EGS monthly payment schedule</b>, <b>month by month</b>, across the entire "
        "period covered by the payment-schedule workbook. For every policy and every "
        "billing month it checks whether the policy was active, what premium was due that "
        "month, and whether EGS paid the correct amount.", BODY))
    S.append(Paragraph("It produces a colour-coded Excel workbook ready for review and action.", BODY))

    # ── Before you start ──────────────────────────────────────────────────────
    S.append(Paragraph("Before you start — what you need", H1))
    S.append(info_table([
        ["File", "Format & notes"],
        ["Stratum CRM export (member list)",
         "CSV (semicolon-delimited) <b>or</b> Excel (.xlsx / .xls). Must include "
         "Personnel/Employee code, ID Number, Status, Inception Date and Cancellation Date."],
        ["EGS payment schedule",
         "Excel workbook with <b>one sheet per month</b> (e.g. “Dec 2024”, “Jan 2025” …). "
         "Each sheet needs Personnel Number, ID Number, Name and the premium amount column."],
    ], [55*mm, doc.width-55*mm]))
    S.append(Spacer(1, 4))
    S.append(Paragraph(
        "<b>No Python or installation is required.</b> The tool is fully self-contained in "
        "the <b>Stratum_Billings_Recon_Tool</b> folder.", BODY))

    # ── How to run ────────────────────────────────────────────────────────────
    S.append(Paragraph("How to run the tool", H1))
    steps = [
        "Double-click <b>“Stratum Billings Recon Tool - Click to Start”</b> (or <b>Stratum_Billings_Recon_Tool.exe</b>). "
        "Your web browser opens automatically.",
        "Upload the <b>Stratum CRM export</b> on the left.",
        "Upload the <b>EGS payment schedule</b> workbook on the right.",
        "Click <b>Run Reconciliation</b>.",
        "Review the on-screen results (totals, the By-Month table, and the detail tabs).",
        "Click <b>Download Stratum Billings Recon Results (Excel)</b> to save the output workbook.",
    ]
    S.append(ListFlowable(
        [ListItem(Paragraph(s, BULLET), value=i+1) for i, s in enumerate(steps)],
        bulletType='1', leftIndent=14, bulletColor=DARK_BLUE,
        bulletFontName='Helvetica-Bold'))
    S.append(Paragraph(
        "Tip: if the browser does not open by itself, open it manually and go to "
        "<b>http://localhost:8501</b>.", SMALL))

    # ── Premium rates ─────────────────────────────────────────────────────────
    S.append(Paragraph("Premium rates applied", H1))
    S.append(Paragraph(
        "One rate per year is applied to each billing month, based on its year. The rates are "
        "pre-filled in the <b>Premium Rates</b> panel on the left and can be changed before you run:", BODY))
    S.append(info_table([
        ["Year", "Premium per member / month"],
        ["2024", "R 227"],
        ["2025", "R 249"],
        ["2026", "R 274"],
    ], [40*mm, 70*mm]))

    # ── How matching works ────────────────────────────────────────────────────
    S.append(Paragraph("How the reconciliation works", H1))
    S.append(Paragraph(
        "For <b>each policy</b> and <b>each month</b> in the EGS workbook, the tool:", BODY))
    S.append(ListFlowable([
        ListItem(Paragraph("Decides if the policy was <b>active that month</b> "
                           "(between the policy's inception and cancellation dates).", BULLET)),
        ListItem(Paragraph("Expects <b>that year’s premium rate</b> (R227 / R249 / R274).", BULLET)),
        ListItem(Paragraph("Finds the payment in <b>that month’s</b> schedule — first by "
                           "<b>Personnel Number</b>, then by <b>13-digit SA ID number</b>.", BULLET)),
        ListItem(Paragraph("Flags the line as matched, wrong amount, missing, or overpaid/inactive.", BULLET)),
        ListItem(Paragraph("<b>Live policies are matched first.</b> If a member has an old cancelled policy and a "
                           "new live one, the payment is matched to the live policy.", BULLET)),
        ListItem(Paragraph("<b>Catch-up payments</b> (one payment that also covers earlier missed months, e.g. "
                           "R476 = R227 + R249) are matched to those months instead of showing as Missing "
                           "and Wrong Amount.", BULLET)),
    ], bulletType='bullet', leftIndent=14, bulletColor=MID_BLUE))
    S.append(Paragraph(
        "<b>Cancelled or Suspended without a cancellation date:</b> by default the policy is treated as not "
        "active and the line gets a note asking for the CRM date to be captured. You can switch this off in "
        "the <b>Options</b> panel. Dates such as 03/04/2025 are read day-first (3 April 2025).", BODY))
    S.append(Paragraph(
        "The ID-number step automatically corrects Excel’s “scientific notation” problem "
        "(e.g. 8.00101E+12), and “Grand Total” rows in the schedules are ignored so monthly "
        "totals stay accurate.", SMALL))

    # ── Colour / flag key ─────────────────────────────────────────────────────
    S.append(Paragraph("Colour & flag key", H1))
    flag_rows = [
        ["MATCHED_OK", "Correct member, correct amount", GREEN],
        ["MATCHED_BY_ID", "Matched via ID fallback, correct amount", CYAN],
        ["OVERPAID_INACTIVE", "Payment received for a cancelled / not-active member", RED],
        ["MISSING", "Active member with no payment that month", YELLOW],
        ["WRONG_AMOUNT", "Matched, but the premium amount is wrong", ORANGE],
        ["CATCH_UP_PAYMENT", "Payment that also covers earlier missed months (see the Note column)", LILAC],
        ["PAID_IN_ARREARS", "A missed month that was paid later by a catch-up payment", LILAC],
    ]
    data = [[Paragraph("<b>Flag</b>", ParagraphStyle('h',parent=CELL,textColor=colors.white)),
             Paragraph("<b>Meaning</b>", ParagraphStyle('h',parent=CELL,textColor=colors.white))]]
    for name, desc, _ in flag_rows:
        data.append([Paragraph(name, CELLB), Paragraph(desc, CELL)])
    t = Table(data, colWidths=[45*mm, doc.width-45*mm], repeatRows=1)
    ts = [('VALIGN',(0,0),(-1,-1),'MIDDLE'),
          ('GRID',(0,0),(-1,-1),0.5,LIGHT_BLUE),
          ('BACKGROUND',(0,0),(-1,0),DARK_BLUE),
          ('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4),
          ('LEFTPADDING',(0,0),(-1,-1),6),('RIGHTPADDING',(0,0),(-1,-1),6)]
    for i, (_,_,bg) in enumerate(flag_rows, start=1):
        ts.append(('BACKGROUND',(0,i),(0,i),bg))
    t.setStyle(TableStyle(ts))
    S.append(t)

    # ── Output workbook ───────────────────────────────────────────────────────
    S.append(Paragraph("The output Excel workbook", H1))
    S.append(info_table([
        ["Sheet", "What it contains"],
        ["1. Summary", "High-level totals (expected, paid, arrears) and flag counts for the whole period. Suitable for management."],
        ["2. By Month", "Expected vs paid vs arrears for <b>each billing month</b>, plus a flag count per month. Use this to sanity-check monthly totals."],
        ["3. Full Detail", "Every policy × every month — the complete working sheet with all flags. "
         "The <b>Note</b> column explains catch-ups, CRM data checks and payments not found in the CRM."],
        ["4. Discrepancies", "Overpaid/Inactive + Wrong Amount lines only. Used to prepare credits and corrections."],
        ["5. Overpaid Inactive", "Payments made for cancelled / not-active members. Total shown at the bottom — request credits from EGS."],
        ["6. Missing Members", "Active members with no payment in a month. Total shown at the bottom — send to EGS Payroll."],
    ], [38*mm, doc.width-38*mm]))

    # ── Troubleshooting ───────────────────────────────────────────────────────
    S.append(Paragraph("Troubleshooting", H1))
    S.append(info_table([
        ["Problem", "What to do"],
        ["The browser does not open",
         "Open a browser manually and go to <b>http://localhost:8501</b>."],
        ["“EGS loaded 0 rows” or a month is missing",
         "Check each schedule sheet name contains a month and year (e.g. “Mar 2025”) and has an "
         "amount column. Use the <b>Billing months detected</b> panel to see which sheets were read."],
        ["ID numbers not matching",
         "In the EGS Excel file, format the ID Number column as <b>Text</b> and re-enter the IDs so Excel "
         "does not convert them to scientific notation."],
        ["Monthly paid looks too high / doubled",
         "Ensure each sheet’s only summary row is a labelled “Grand Total” — the tool removes those automatically."],
        ["A line says “no cancellation date”",
         "The CRM status is Cancelled/Suspended but no cancellation date is captured. Add the date in the CRM "
         "and re-run, so the correct months are expected."],
        ["Results disappear",
         "Results now stay on screen after Download. Clicking <b>Run Reconciliation</b> again starts a new run."],
        ["CRM columns not found",
         "Confirm the export includes Personnel/Employee code, ID Number, Status, Inception Date and Cancellation Date columns."],
    ], [50*mm, doc.width-50*mm]))

    # ── Contact ───────────────────────────────────────────────────────────────
    S.append(Spacer(1, 6))
    S.append(HRFlowable(width="100%", thickness=0.6, color=LIGHT_BLUE))
    S.append(Paragraph(
        "For support with this tool, contact the Stratum Benefits Operations team: "
        "<b>gawie.pottas@stratumbenefits.co.za</b>", SMALL))
    S.append(Paragraph("Stratum Benefits (Pty) Ltd  |  Confidential  |  December 2026", SMALL))

    doc.build(S)
    print("PDF written:", OUT)


if __name__ == '__main__':
    build()
