"""
build_guide_pdf.py
Generates: "BOCC Dashboard - User Guide.pdf"
A branded, plain-English guide for Natascha explaining the updated Billing
Operations Control Centre dashboard, how to use it, and best practices.
"""

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, white
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
                                ListFlowable, ListItem, KeepTogether, PageBreak, HRFlowable)
from svglib.svglib import svg2rlg

import os, sys
OUT       = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "BOCC Dashboard - User Guide.pdf")
_HERE = os.path.dirname(os.path.abspath(__file__))
LOGO_PATH = next((p for p in (os.path.join(_HERE, "assets", "stratum-logo.svg"),
                              os.path.join(_HERE, "Billings Operations Control Centre", "assets", "stratum-logo.svg"))
                  if os.path.exists(p)), "")

# ── Brand palette (matches the dashboard) ─────────────────────────────────────
ORANGE = HexColor("#FE5E00")
DARK   = HexColor("#2C2C2C")
GREY   = HexColor("#5A5A5A")
MUTED  = HexColor("#8A8A8A")
PALE   = HexColor("#FFF1E8")
LINE   = HexColor("#E2E2E2")
GREEN  = HexColor("#2E7D32")
REDC   = HexColor("#C0392B")
AMBER  = HexColor("#B8860B")

MARGIN = 18 * mm

# ── Logo loader ───────────────────────────────────────────────────────────────
def load_logo(target_w):
    d = svg2rlg(LOGO_PATH)
    sc = target_w / d.width
    d.scale(sc, sc)
    d.width *= sc
    d.height *= sc
    return d

# ── Styles ──────────────────────────────────────────────────────────────────
def S(name, **kw):
    base = dict(fontName="Helvetica", fontSize=10.5, leading=15, textColor=DARK)
    base.update(kw)
    return ParagraphStyle(name, **base)

st_h1     = S("h1", fontName="Helvetica-Bold", fontSize=16, leading=20, textColor=ORANGE,
              spaceBefore=16, spaceAfter=6)
st_h2     = S("h2", fontName="Helvetica-Bold", fontSize=12, leading=16, textColor=DARK,
              spaceBefore=11, spaceAfter=3)
st_body   = S("body", spaceAfter=6)
st_bullet = S("bullet", spaceAfter=3, leading=14)
st_small  = S("small", fontSize=9, leading=12, textColor=GREY)
st_callout= S("callout", fontSize=10, leading=14, textColor=DARK)
st_cover_t= S("cov_t", fontName="Helvetica-Bold", fontSize=30, leading=34, textColor=DARK,
              alignment=TA_CENTER)
st_cover_s= S("cov_s", fontName="Helvetica", fontSize=14, leading=20, textColor=ORANGE,
              alignment=TA_CENTER)
st_cover_m= S("cov_m", fontSize=10.5, leading=16, textColor=GREY, alignment=TA_CENTER)
st_th     = S("th", fontName="Helvetica-Bold", fontSize=9.5, leading=12, textColor=white)
st_td     = S("td", fontSize=9.5, leading=13, textColor=DARK)
st_tdb    = S("tdb", fontName="Helvetica-Bold", fontSize=9.5, leading=13, textColor=DARK)

# ── Flowable helpers ──────────────────────────────────────────────────────────
def bullets(items, style=st_bullet):
    return ListFlowable(
        [ListItem(Paragraph(t, style), leftIndent=6, value="•") for t in items],
        bulletType="bullet", bulletColor=ORANGE, bulletFontSize=9, leftIndent=12, spaceAfter=6)

def callout(title, body_html, tone=ORANGE):
    inner = []
    if title:
        inner.append(Paragraph(f'<b>{title}</b>', S("ci", fontName="Helvetica-Bold",
                     fontSize=10.5, leading=14, textColor=tone, spaceAfter=3)))
    inner.append(Paragraph(body_html, st_callout))
    t = Table([[inner]], colWidths=[170 * mm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), PALE),
        ("LINEBEFORE", (0, 0), (0, -1), 3, tone),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LEFTPADDING", (0, 0), (-1, -1), 12),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
    ]))
    return KeepTogether(t)

def datatable(header, rows, widths):
    data = [[Paragraph(h, st_th) for h in header]]
    for r in rows:
        data.append([Paragraph(c, st_td) for c in r])
    t = Table(data, colWidths=widths, repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), DARK),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("LINEBELOW", (0, 0), (-1, -1), 0.5, LINE),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]
    for i in range(1, len(data)):
        if i % 2 == 0:
            style.append(("BACKGROUND", (0, i), (-1, i), HexColor("#FAFAFA")))
    t.setStyle(TableStyle(style))
    return t

# ── Page furniture (header strip + footer) ────────────────────────────────────
def on_cover(canvas, doc):
    canvas.saveState()
    w, h = A4
    canvas.setFillColor(DARK);   canvas.rect(0, h - 14 * mm, w, 14 * mm, stroke=0, fill=1)
    canvas.setFillColor(ORANGE); canvas.rect(0, h - 16 * mm, w, 2 * mm, stroke=0, fill=1)
    canvas.setFillColor(ORANGE); canvas.rect(0, 0, w, 8 * mm, stroke=0, fill=1)
    canvas.restoreState()

def on_body(canvas, doc):
    canvas.saveState()
    w, h = A4
    canvas.setFillColor(ORANGE); canvas.rect(0, h - 10 * mm, w, 1.4 * mm, stroke=0, fill=1)
    canvas.setFont("Helvetica", 8); canvas.setFillColor(MUTED)
    canvas.drawString(MARGIN, h - 8.2 * mm, "Billing Operations Control Centre  ·  Dashboard Guide")
    canvas.setStrokeColor(LINE); canvas.setLineWidth(0.5)
    canvas.line(MARGIN, 12 * mm, w - MARGIN, 12 * mm)
    canvas.setFont("Helvetica", 8); canvas.setFillColor(MUTED)
    canvas.drawString(MARGIN, 8.5 * mm, "Stratum Benefits")
    canvas.drawRightString(w - MARGIN, 8.5 * mm, "Page %d" % doc.page)
    canvas.restoreState()

# ── Build the story ───────────────────────────────────────────────────────────
story = []

# COVER
story.append(Spacer(1, 46 * mm))
logo = load_logo(95 * mm)
lt = Table([[logo]], colWidths=[170 * mm]); lt.setStyle(TableStyle([("ALIGN", (0,0), (-1,-1), "CENTER")]))
story.append(lt)
story.append(Spacer(1, 16 * mm))
story.append(Paragraph("Billing Operations<br/>Control Centre", st_cover_t))
story.append(Spacer(1, 5 * mm))
story.append(Paragraph("Dashboard Guide &amp; Best Practices", st_cover_s))
story.append(Spacer(1, 30 * mm))
story.append(Paragraph("Prepared for Natascha Pottas", st_cover_m))
story.append(Paragraph("Updated December 2026", st_cover_m))
story.append(PageBreak())

# 1. WELCOME / WHAT'S NEW
story.append(Paragraph("Welcome to the updated dashboard", st_h1))
story.append(Paragraph(
    "The Billing Operations Control Centre (BOCC) is a single dashboard that turns your "
    "daily <b>Billing Tracker</b> and <b>OWLS Daily Balance Report</b> into a clear, "
    "at-a-glance view of where every group stands. It runs entirely on your own PC in any "
    "web browser &mdash; no Excel macros, no internet, and nothing to install.", st_body))

story.append(Paragraph("What changed in this update", st_h2))
story.append(Paragraph(
    "The December 2026 release changes how billings are classified, so the counts match the "
    "department's definitions. Every row now shows <b>which rule was applied</b>:", st_body))
story.append(datatable(
    ["Change", "What the dashboard now does"],
    [["Provisionals and finals were being mixed up",
      "Provisional billings (Provisional Billings sheet, col E) and final invoices "
      "(Final Billings Tracker sheet, col G) are now tracked and reported separately."],
     ["Overdue items weren't picking up",
      "Overdue is now read from the due day in col E / col G against today's date, using the "
      "tracker month from the file name."],
     ["Finals due on the 1st",
      "Finals dated the 1st are treated as due on the 1st of the <b>following</b> month, so "
      "they are not flagged early."],
     ["Released / Manual / OWLS",
      "Follow the agreed definitions (see <b>How the dashboard decides things</b>). "
      "&ldquo;Will send manual&rdquo; no longer counts as sent, and OWLS is a system-issue tag."],
     ["Annual billings",
      "&ldquo;Annual Billing&rdquo; counts as <b>not due</b>: annual billings are released in December "
      "through a separate process, so they are never overdue."],
     ["Credit balances",
      "Balances in credit are banded like balances owing, and marked &ldquo;(credit)&rdquo;."],
     ["Tracker month",
      "A warning appears if the month can't be read from the file name or the tracker is for a past "
      "month, with a month picker to correct it."],
     ["Share sections with the team",
      "Five key sections now export to Excel with one click, plus an Export all button."]],
    [62 * mm, 108 * mm]))
story.append(Spacer(1, 4 * mm))
story.append(callout("In short",
    "Give the dashboard the two daily files and it does the rest &mdash; highlighting what is "
    "overdue, what needs manual attention, where OWLS issues sit, and which groups carry the "
    "highest outstanding balances."))

# 2. DAILY WORKFLOW
story.append(Paragraph("Your daily routine", st_h1))
story.append(Paragraph("Five simple steps each morning:", st_body))
story.append(ListFlowable([
    ListItem(Paragraph("<b>Download today's OWLS Daily Balance Report</b> from OWLS and save it.", st_bullet)),
    ListItem(Paragraph("<b>Open</b> the file <font face='Courier'>BOCC Dashboard - December 2026.html</font> "
                       "(double-click &mdash; it opens in Edge or Chrome).", st_bullet)),
    ListItem(Paragraph("<b>Drag the Billing Tracker</b> onto the left upload box "
                       "(or click it to browse).", st_bullet)),
    ListItem(Paragraph("<b>Drag the OWLS report</b> onto the right upload box.", st_bullet)),
    ListItem(Paragraph("<b>Review</b> the dashboard, then export and share the daily reports "
                       "with the team.", st_bullet)),
], bulletType="1", leftIndent=14, bulletColor=ORANGE, spaceAfter=6))
story.append(callout("Keep the month in the file name",
    "The dashboard reads the billing month from the tracker's file name &mdash; for example "
    "<b>&ldquo;Billing Tracker - June 2026.xlsx&rdquo;</b>. Always keep the month and year in "
    "the name so the overdue dates calculate correctly. If it can't, an amber warning appears and "
    "you can pick the month in the status bar.", tone=AMBER))

story.append(PageBreak())

# 3. UNDERSTANDING THE DASHBOARD
story.append(Paragraph("Understanding each section", st_h1))

story.append(Paragraph("The KPI cards (top row)", st_h2))
story.append(Paragraph("Eight headline numbers update the moment your files load:", st_body))
story.append(bullets([
    "<b>Total Groups</b> &mdash; how many groups are on the tracker.",
    "<b>Provisional Overdue</b> &mdash; provisionals not yet sent whose date (col E) has passed.",
    "<b>Provisional Manual</b> &mdash; provisionals released manually by a billings specialist.",
    "<b>OWLS Issues</b> &mdash; groups where OWLS is mentioned (system issues to report to the developer).",
    "<b>Final Overdue</b> &mdash; final invoices not yet sent whose date (col G) has passed.",
    "<b>Finals Released</b> &mdash; how many final invoices have already gone out.",
    "<b>High-Risk Balance</b> &mdash; groups owing, or in credit, 50%+ of their premium.",
    "<b>Net Outstanding</b> &mdash; total outstanding across all matched groups.",
]))

story.append(Paragraph("Provisional vs Final progress", st_h2))
story.append(Paragraph(
    "Two side-by-side panels show how each process is tracking: the percentage released, plus "
    "counts of Released, Not Sent, Overdue, Manual and OWLS. Annual billings are left out of the "
    "percentage. This is the quickest way to see "
    "whether the team is on top of provisionals and finals independently.", st_body))

story.append(Paragraph("Immediate Action List", st_h2))
story.append(Paragraph(
    "A prioritised list of the groups that need attention first &mdash; high balances and "
    "multi-flag accounts &mdash; sorted by outstanding amount, with the owner and status shown.", st_body))

story.append(Paragraph("Provisional Overdue &amp; Final Overdue", st_h2))
story.append(Paragraph(
    "Two separate tables list exactly which groups are overdue on provisionals and which on "
    "finals, with the due day, outstanding balance and any Manual / OWLS flags.", st_body))

story.append(Paragraph("Groups in OWLS not on Billing Tracker", st_h2))
story.append(Paragraph(
    "Any group that appears in OWLS but isn't on your tracker &mdash; useful for catching "
    "groups that may need to be added, or that are inactive but still carrying a balance.", st_body))

story.append(Paragraph("Group Balance Summary (OWLS)", st_h2))
story.append(Paragraph(
    "The full balance table for every group: live and cancelled policies, premium, outstanding, "
    "the outstanding as a percentage of premium, and a risk rating. You can search it, sort any "
    "column, and export it to Excel.", st_body))

story.append(PageBreak())

# 4. HOW IT DECIDES
story.append(Paragraph("How the dashboard decides things", st_h1))
story.append(Paragraph("So the numbers are easy to trust, here is the logic it applies:", st_body))

story.append(Paragraph("Has a billing been sent?", st_h2))
story.append(datatable(
    ["Status", "Rule"],
    [["Released", "The billing or final invoice was sent out. <b>Billing Released (col L)</b> shows the "
      "checking-file text, e.g. &ldquo;Template Report Checking (StratumBillingsSummary): 2026/06/02&rdquo;, "
      "a date, &ldquo;Yes&rdquo; or &ldquo;released&rdquo;."],
     ["Manual", "Released by the billings specialist instead of the system: &ldquo;manual&rdquo; together "
      "with sent/released (&ldquo;Manual Released&rdquo;, &ldquo;Manual sent&rdquo;) in Billing Released, "
      "Notes or the reason column. Counts as released. &ldquo;Will send manual&rdquo; does not."],
     ["OWLS", "The word OWLS in Billing Released, Notes or the reason column. A system-issue tag to report "
      "to the developer; it does not by itself mean the billing was sent."],
     ["Annual", "&ldquo;Annual Billing&rdquo;: not due. Released in December through a separate process."],
     ["Check", "Billing Released has other text (e.g. &ldquo;Billing not pulling members details&rdquo;). "
      "Not counted as released &mdash; check the row."],
     ["Not Sent / In Progress", "No release recorded. In Progress when Notes has text."]],
    [32 * mm, 138 * mm]))
story.append(Paragraph(
    "Hover over a group in the overdue lists, or read the <b>Rule Applied</b> column in the exports, "
    "to see exactly why it was classified that way. The export also has a <b>Rules</b> sheet.", st_body))

story.append(Paragraph("When is something overdue?", st_h2))
story.append(bullets([
    "<b>Provisional:</b> not sent, and the day in col E has already passed this month.",
    "<b>Annual billings</b> are never overdue.",
    "<b>Final:</b> not sent, and the day in col G has already passed.",
    "<b>The 1st rule:</b> finals dated the 1st are due on the 1st of the <b>next</b> month, so "
    "they are never flagged early.",
]))

story.append(Paragraph("Balance risk", st_h2))
story.append(Paragraph(
    "Risk is based on the balance as a <b>percentage of premium</b>, not a fixed Rand amount &mdash; "
    "so a small group that owes most of its premium is still flagged. Credit balances use the same "
    "bands and are marked &ldquo;(credit)&rdquo;:", st_body))
story.append(datatable(
    ["Risk", "Balance owing or in credit vs premium"],
    [["Critical", "More than 201%"],
     ["High", "101% – 200%"],
     ["Medium", "50% – 100%"],
     ["Low", "Below 50%"]],
    [40 * mm, 130 * mm]))

story.append(Paragraph("Specialist / owner", st_h2))
story.append(Paragraph(
    "Workload and ownership are taken from the <b>policygroup_internalaccountmanager</b> column, "
    "so each specialist's accounts, overdue items and flags roll up correctly.", st_body))

# 5. EXPORTING
story.append(Paragraph("Exporting daily reports", st_h1))
story.append(Paragraph(
    "Each of the five key sections has a small <b>&ldquo;Excel&rdquo;</b> button in its header, and "
    "there is an <b>&ldquo;Export all daily reports&rdquo;</b> button next to the status bar. Files "
    "download to your Downloads folder, ready to attach or share on Teams.", st_body))
story.append(bullets([
    "Immediate Action List",
    "Provisional Overdue",
    "Final Overdue",
    "Groups in OWLS not on Billing Tracker",
    "Group Balance Summary (OWLS)",
    "Rules (how each status was decided)",
]))
story.append(callout("Opening the exported files",
    "The exports keep the dashboard's look (orange headings, coloured risk ratings). When Excel "
    "opens one it may ask to confirm the file format &mdash; click <b>Yes</b> and it opens normally.",
    tone=AMBER))

# 6. BEST PRACTICES
story.append(Paragraph("Best practices &amp; tips", st_h1))
story.append(bullets([
    "<b>Refresh daily</b> with the newest OWLS report so balances and overdue counts stay current.",
    "<b>Keep the month in the tracker file name</b> (e.g. &ldquo;Billing Tracker - June 2026.xlsx&rdquo;).",
    "<b>Keep Billing Released (col L) and Notes (col M) consistent</b> &mdash; write &ldquo;Manual Released&rdquo; "
    "or &ldquo;Manual sent&rdquo; once a manual billing has gone out, and mention OWLS for system issues.",
    "<b>Use the column headings as they are</b> &mdash; the dashboard finds columns by their headings, "
    "so renaming them can stop a column being read.",
    "<b>Don't edit the OWLS report</b> &mdash; load it exactly as downloaded.",
    "<b>Work the Immediate Action List top-down</b> &mdash; it's already prioritised by balance and flags.",
    "<b>You can reload anytime</b> &mdash; drop a newer file onto the same box to refresh that half.",
]))

# 7. TROUBLESHOOTING
story.append(Paragraph("If something looks wrong", st_h1))
story.append(datatable(
    ["What you see", "Likely cause &amp; fix"],
    [["Everything shows as unmatched, or 0 provisionals / manuals / OWLS",
      "A column heading on the tracker was changed. Restore the original headings "
      "(especially col E and col M) and reload."],
     ["Overdue dates look wrong",
      "Check the month and year in the tracker's file name, or pick the month in the status bar."],
     ["A billing shows as &ldquo;Check&rdquo;",
      "Billing Released has text that isn't a release. Hover over the row to see the text."],
     ["A group is missing",
      "If it's on OWLS but not the tracker it appears under &ldquo;Groups in OWLS not on Billing "
      "Tracker&rdquo;. If it's on neither, it isn't in the source files."],
     ["The page looks blank",
      "Make sure both files have finished loading (each upload box turns green)."]],
    [62 * mm, 108 * mm]))
story.append(Spacer(1, 6 * mm))
story.append(HRFlowable(width="100%", thickness=0.6, color=LINE))
story.append(Spacer(1, 3 * mm))
story.append(Paragraph(
    "Questions or changes? Send them through and the dashboard can be updated &mdash; you only "
    "ever need the single file <font face='Courier'>BOCC Dashboard - December 2026.html</font>.", st_small))

# ── Render ─────────────────────────────────────────────────────────────────────
doc = SimpleDocTemplate(OUT, pagesize=A4,
                        leftMargin=MARGIN, rightMargin=MARGIN,
                        topMargin=22 * mm, bottomMargin=18 * mm,
                        title="BOCC Dashboard - User Guide",
                        author="Stratum Benefits")

def first_page(canvas, doc):  on_cover(canvas, doc)
def later_pages(canvas, doc): on_body(canvas, doc)

doc.build(story, onFirstPage=first_page, onLaterPages=later_pages)
print("DONE:", OUT)
