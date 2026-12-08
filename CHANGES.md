# Changes

## December 2026 – Phase 3 usability

### Recon Tool
- **Run history.** Each run is saved (key columns only) to `Recon History\<EGS>\<date_time>.csv` next to the tool. The folder can be changed or saving switched off in the sidebar. These files contain member data and stay on the PC; they are never committed.
- **Since the last run.** After a run the tool compares with the previous run for the same EGS and shows what was *Resolved* (missing premium now paid, with the Rand value recovered), *Changed*, *Still open*, *New issue* or *Not in this run*. The same list is in the Excel report on a **Since Last Run** sheet.

### BOCC Dashboard
- **Team notes per group** (📝 on each group row): note, owner and follow-up date, kept in the browser and exported in the Notes column.
- **Changes since last load**: a daily snapshot is kept (14 days) and the dashboard lists groups that were released, became overdue, moved risk band, changed balance by a notable amount, or appeared/disappeared since the previous day.
- **Query, Recon and OWLS trackers** replace the separate sheets in the .xlsm workbook; OWLS issues can be added straight from the tracker rows for the developer report.
- **📋 Copy summary** (next to Export): after uploading the reports, opens the day's summary – release progress, overdue counts by specialist, the oldest overdue groups with their notes, changes since yesterday, follow-ups due and open tracker items – ready to edit and paste into Outlook or Teams. Nothing is sent automatically; reports are still uploaded by hand (no scheduling, decided 8 Dec).
- **Backup / restore** of all team data to a JSON file, so notes survive a browser reset or move to another PC.

## December 2026 – Phase 1 accuracy fixes

### Recon Tool (`recon/recon_app.py`)
- **Active policies are matched first.** A member with an old cancelled policy and a new live one no longer gets a false *Overpaid Inactive* on the old policy and a false *Missing* on the live one. On the BCX Dec 2024–May 2026 sample this removed 95 false pairs: Overpaid Inactive 110 → 15 lines (R26,741 → R2,615) and Missing 994 → 889 (R254,022 → R227,381 to collect). Expected and paid totals are unchanged.
- **Catch-up payments.** When a payment exceeds the month's premium by exactly the premiums of earlier missed months, the payment is flagged `CATCH_UP_PAYMENT` and those months `PAID_IN_ARREARS` (lilac). Amounts are not moved, so totals stay cash-accurate.
- **Cancelled / Suspended without a cancellation date** is treated as not active (sidebar option, on by default) and the line gets a note asking for the CRM date.
- **Dates** are read day-first (03/04/2025 = 3 April) unless they are ISO (2025-04-03).
- New **Note** column explains catch-ups, CRM data checks and payments not found in the CRM.
- Results stay on screen after clicking Download.

### BOCC Dashboard (`dashboard/build_dashboard.py` → `BOCC Dashboard - December 2026.html`)
- **Released / Manual / OWLS follow the agreed definitions**:
  - *Released*: Billing Released shows the checking-file text ("Template Report Checking (…): date"), a date, "Yes" or "released".
  - *Manual*: "manual" together with sent/released ("Manual Released", "Manual sent"). Counts as released. "Will send manual" does not.
  - *OWLS*: the word OWLS in Billing Released, Notes or the Manual/OWLS reason column – a system-issue tag, it does not mark a billing as sent.
  - *Annual*: "Annual Billing" in Billing Released or Notes means **not due** – annual billings are released in December through a separate process outside the tracker, so they are never overdue and are left out of the progress totals.
  - Other text in Billing Released (e.g. "Billing not pulling members details") is not counted as released and shows as **Check**.
- Every classification has a **Rule Applied** explanation (tooltip on screen, column in the exports) and the export has a **Rules** sheet.
- **Credit balances** are banded like outstanding balances (50–100% Medium, 101–200% High, over 201% Critical), labelled "(credit)".
- Overdue lists flag "High Bal" by the % rule instead of the old R50,000 amount.
- OWLS policies with other statuses (e.g. Suspended) are counted in an **Other Status** column instead of disappearing.
- **Tracker month check**: a warning when the month can't be read from the file name or the tracker is for a past month, plus a month picker.
- Day numbers can no longer be misread from full dates (2026/03/05 → 5, not 20).
