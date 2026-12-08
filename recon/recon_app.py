"""
Stratum Billings Recon Tool
Stratum Benefits (Pty) Ltd
--------------------------------------------------
MONTH-BY-MONTH reconciliation.
Each EGS payment-schedule sheet = one billing month. Every active policy is
reconciled against EACH month's schedule using the premium rates entered for
that reconciliation.
Matching cascade per month: Personnel Number → SA ID Number.
--------------------------------------------------
"""

import io
import re
import calendar
from collections import defaultdict

import streamlit as st
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

# ── Stratum brand colours (2026 Design System) ───────────────────────────────
# Stratum orange is the primary accent; corporate dark grey is the ink colour.
# Names kept generic (DARK_BLUE etc.) so existing code keeps working; values are
# repointed to the official Stratum palette.
DARK_BLUE   = "3D3935"   # Stratum Dark Grey (corporate ink) – headers, banners
MID_BLUE    = "FF6A13"   # Stratum Orange – accent / section sub-heads
LIGHT_BLUE  = "E7E3DD"   # warm hairline / borders
PALE_BLUE   = "FFF1E7"   # pale orange tint – alternating fills / summary
WHITE       = "FFFFFF"
LIGHT_GREY  = "FAF8F5"   # warm paper – alternating rows
NEUTRAL     = "7C878E"   # Stratum Light Grey – secondary text
# Flag fills – Stratum pastel tints (kept visually distinct & legible)
GREEN_FILL  = "D0E7C1"   # Pastel Light Green  → MATCHED_OK
CYAN_FILL   = "C4E6F3"   # Pastel Cyan         → MATCHED_BY_ID
RED_FILL    = "FCD3C1"   # Pastel Red          → OVERPAID_INACTIVE
ORANGE_FILL = "FDD6BB"   # Pastel Orange       → WRONG_AMOUNT
YELLOW_FILL = "FFF5C0"   # Pastel Yellow       → MISSING

# ── Premium-rate and EGS helpers ─────────────────────────────────────────────
DEFAULT_PREMIUM_RATES = {2024: 227.0, 2025: 249.0, 2026: 274.0}
RATE_YEARS = range(2024, 2031)

def rate_for_year(year: int, premium_rates: dict) -> float:
    """Return the user-entered premium rate for a billing year."""
    rate = float(premium_rates.get(year, 0) or 0)
    if rate <= 0:
        raise ValueError(f'Please enter a premium rate for {year} before running the reconciliation.')
    return rate

def derive_egs_name(filename: str) -> str:
    """Derive an EGS name from a file such as 'PPECB Payment Schedule.xlsx'."""
    stem = re.sub(r'\.(xlsx?|xls)$', '', str(filename or ''), flags=re.IGNORECASE)
    stem = re.sub(r'[_-]+', ' ', stem)
    stem = re.sub(r'\b(payment|payments)\s+schedule\b', '', stem, flags=re.IGNORECASE)
    stem = re.sub(r'\s+', ' ', stem).strip(' -_')
    return stem or 'EGS'

# ── Month-name parsing for EGS sheet names ────────────────────────────────────
MONTH_NAMES = {
    'jan': 1, 'january': 1,
    'feb': 2, 'february': 2,
    'mar': 3, 'march': 3,
    'apr': 4, 'april': 4,
    'may': 5,
    'jun': 6, 'june': 6,
    'jul': 7, 'july': 7,
    'aug': 8, 'august': 8,
    'sep': 9, 'sept': 9, 'september': 9,
    'oct': 10, 'october': 10,
    'nov': 11, 'november': 11,
    'dec': 12, 'december': 12,
}

def parse_period_from_sheet(sheet_name: str):
    """
    Parse a sheet name like 'Dec 2024', 'April 2026', 'Gap cover May 2026'
    into (period_key='YYYY-MM', label='Mon YYYY', year, month).
    Returns None if no month/year can be found.
    """
    s = str(sheet_name).lower()
    ym = re.search(r'(20\d{2})', s)
    if not ym:
        return None
    year = int(ym.group(1))
    month = None
    for token in re.split(r'[^a-z]+', s):
        if token in MONTH_NAMES:
            month = MONTH_NAMES[token]
            break
    if month is None:
        return None
    key = f'{year:04d}-{month:02d}'
    label = f'{calendar.month_abbr[month]} {year}'
    return key, label, year, month

# ── ID normalisation – solves scientific notation issue ──────────────────────
def normalise_id(val) -> str:
    """Normalise an SA ID number to a 13-character string."""
    if pd.isna(val) or val is None:
        return ""
    if isinstance(val, float):
        val = int(val)
    s = str(val).strip()
    s = re.sub(r'[^0-9]', '', s)
    if not s:
        return ""
    return s.zfill(13)

# ── Personnel Number normalisation ────────────────────────────────────────────
def normalise_pno(val) -> str:
    if pd.isna(val) or val is None:
        return ""
    s = str(val).strip()
    # Strip a trailing ".0" that Excel adds when reading numbers as floats
    if re.fullmatch(r'\d+\.0', s):
        s = s[:-2]
    return s

def parse_date(val):
    """Parse a CRM date cell to a pandas Timestamp, or NaT."""
    if pd.isna(val) or str(val).strip() == '':
        return pd.NaT
    return pd.to_datetime(val, errors='coerce', dayfirst=False)

# ══════════════════════════════════════════════════════════════════════════════
#  CRM loader (CSV or Excel)
# ══════════════════════════════════════════════════════════════════════════════
def load_crm(file) -> pd.DataFrame:
    """Load Stratum CRM export – CSV (Latin-1, semicolon) or Excel (.xlsx/.xls)."""
    content = file.read()
    name = (file.name or '').lower()
    if name.endswith('.xlsx') or name.endswith('.xls'):
        df_raw = pd.read_excel(io.BytesIO(content), header=None, dtype=str)
        keywords = {'personnel', 'employee', 'id', 'name', 'status', 'member',
                    'number', 'policy', 'inception'}
        best_row, best_score = 0, 0
        for i, row in df_raw.head(15).iterrows():
            score = sum(1 for cell in row.values
                        if any(kw in str(cell).lower() for kw in keywords))
            if score > best_score:
                best_score, best_row = score, i
        df = pd.read_excel(io.BytesIO(content), header=best_row, dtype=str)
    else:
        df = pd.read_csv(io.BytesIO(content), sep=';', encoding='latin-1',
                         dtype=str, low_memory=False)

    df.columns = [str(c).strip() for c in df.columns]
    col_map = {}
    for col in df.columns:
        cl = re.sub(r'[^a-z0-9]', '', col.lower())

        # Personnel / employee number
        if any(kw in cl for kw in ['personnelno', 'personnelnumber', 'empno',
                                    'staffno', 'employeecode', 'employeenumber',
                                    'membercode', 'industrynumber', 'industryno']):
            col_map.setdefault('PersonnelNo', col)
        # SA ID number
        elif cl in ('idnumber', 'idno', 'rsaidnumber', 'rsaid'):
            col_map['IDNumber'] = col
        elif 'idnumber' in cl and 'alternative' not in cl and 'policy' not in cl:
            col_map.setdefault('IDNumber', col)
        # Member / client name
        elif any(kw in cl for kw in ['clientname', 'membername', 'employeename', 'fullname']):
            col_map['MemberName'] = col
        elif 'name' in cl and any(kw in cl for kw in ['client', 'member', 'employee']):
            col_map.setdefault('MemberName', col)
        # Policy number
        elif cl in ('policynumber', 'policyno', 'policy'):
            col_map.setdefault('PolicyNumber', col)
        # Plan / product
        elif any(kw in cl for kw in ['productname', 'planname', 'benefit']):
            col_map.setdefault('Plan', col)
        elif cl in ('plan', 'product'):
            col_map.setdefault('Plan', col)
        # Status
        elif cl in ('status', 'memberstatus', 'policystatus'):
            col_map['Status'] = col
        elif 'status' in cl:
            col_map.setdefault('Status', col)
        # Inception / start date
        elif any(kw in cl for kw in ['inceptiondate', 'inception', 'startdate',
                                      'commencementdate', 'commencement']):
            col_map.setdefault('InceptionDate', col)
        # Cancellation / end date
        elif any(kw in cl for kw in ['cancellationdate', 'cancellation', 'canceldate',
                                      'terminationdate', 'termination', 'enddate', 'exitdate']):
            col_map.setdefault('CancellationDate', col)

    df = df.rename(columns={v: k for k, v in col_map.items()})
    for req in ['PersonnelNo', 'IDNumber', 'MemberName', 'Status',
                'PolicyNumber', 'InceptionDate', 'CancellationDate']:
        if req not in df.columns:
            df[req] = ''
    if 'Plan' not in df.columns:
        df['Plan'] = ''

    df['_pno'] = df['PersonnelNo'].apply(normalise_pno)
    df['_id']  = df['IDNumber'].apply(normalise_id)
    df['_inception']    = df['InceptionDate'].apply(parse_date)
    df['_cancellation'] = df['CancellationDate'].apply(parse_date)
    # Drop fully empty rows
    df = df.dropna(how='all')
    return df

# ══════════════════════════════════════════════════════════════════════════════
#  BCX payment schedule loader – reads ALL monthly sheets
# ══════════════════════════════════════════════════════════════════════════════
def find_header_row(df_raw) -> int:
    keywords = {'personnel', 'employee', 'id', 'amount', 'name', 'number',
                'deduction', 'gap', 'premium', 'total'}
    best_row, best_score = 0, 0
    for i, row in df_raw.head(15).iterrows():
        score = sum(1 for cell in row.values
                    if any(kw in str(cell).lower() for kw in keywords))
        if score > best_score:
            best_score, best_row = score, i
    return best_row

def _detect_bcx_columns(df):
    """Return a rename map for one BCX sheet."""
    col_map = {}
    for col in df.columns:
        cl = re.sub(r'[^a-z0-9]', '', col.lower())
        if any(kw in cl for kw in ['personnelno', 'personnelnumber', 'empno',
                                    'staffno', 'employeecode', 'employeenumber',
                                    'membercode', 'industrynumber', 'industryno']):
            col_map.setdefault('BCX_PersonnelNo', col)
        elif cl in ('idnumber', 'idno', 'rsaidnumber', 'rsaid', 'southafricanidnumber'):
            col_map['BCX_IDNumber'] = col
        elif cl in ('passportnumber', 'passport') and 'BCX_IDNumber' not in col_map:
            col_map.setdefault('BCX_IDNumber', col)
        elif cl in ('clientname', 'membername', 'employeename', 'fullname',
                    'firstname', 'lastname', 'name'):
            col_map['BCX_Name'] = col
        elif any(kw in cl for kw in ['clientname', 'membername', 'employeename',
                                      'lastname', 'firstname']):
            col_map.setdefault('BCX_Name', col)
        elif any(kw in cl for kw in ['grosspremium', 'riskpremium', 'totalpremium',
                                      'retailpremium', 'netpremium', 'deductionamount',
                                      'contributionamount']):
            col_map.setdefault('Amount_Paid', col)
        elif any(kw in cl for kw in ['deduction', 'contribution', 'amount', 'premium']):
            col_map.setdefault('Amount_Paid', col)
    return col_map

def _parse_amount(v):
    try:
        return float(re.sub(r'[^\d.\-]', '', str(v)))
    except Exception:
        return 0.0

def load_bcx(file) -> pd.DataFrame:
    """
    Load every monthly sheet from the BCX workbook into one long DataFrame.
    Each sheet whose name contains a month + year becomes one billing period.
    """
    content = file.read()
    xl = pd.ExcelFile(io.BytesIO(content))
    frames = []
    skipped = []

    for sheet in xl.sheet_names:
        period = parse_period_from_sheet(sheet)
        if period is None:
            skipped.append(sheet)
            continue
        period_key, period_label, year, month = period

        df_raw = pd.read_excel(io.BytesIO(content), sheet_name=sheet, header=None, dtype=str)
        header_row = find_header_row(df_raw)
        df = pd.read_excel(io.BytesIO(content), sheet_name=sheet, header=header_row, dtype=str)
        df.columns = [str(c).strip() for c in df.columns]

        col_map = _detect_bcx_columns(df)
        # Numeric fallback for the amount column (e.g. a column literally called "GAP Cover")
        if 'Amount_Paid' not in col_map:
            mapped = set(col_map.values())
            for col in df.columns:
                if col in mapped:
                    continue
                nums = pd.to_numeric(df[col], errors='coerce').dropna()
                if len(nums) > 0 and nums.between(50, 5000).mean() >= 0.8:
                    col_map['Amount_Paid'] = col
                    break

        df = df.rename(columns={v: k for k, v in col_map.items()})
        for req in ['BCX_PersonnelNo', 'BCX_IDNumber', 'BCX_Name', 'Amount_Paid']:
            if req not in df.columns:
                df[req] = ''

        df = df.dropna(how='all')
        df = df[df['Amount_Paid'].notna()]
        df = df[df['Amount_Paid'].astype(str).str.strip() != '']
        if len(df) == 0:
            continue

        out = pd.DataFrame({
            'Period':      period_key,
            'PeriodLabel': period_label,
            'BCX_PersonnelNo': df['BCX_PersonnelNo'].values,
            'BCX_IDNumber':    df['BCX_IDNumber'].values,
            'BCX_Name':        df['BCX_Name'].values,
            'Amount_Paid':     [_parse_amount(v) for v in df['Amount_Paid'].values],
        })
        out['_pno'] = out['BCX_PersonnelNo'].apply(normalise_pno)
        out['_id']  = out['BCX_IDNumber'].apply(normalise_id)
        # Drop "Grand Total" / subtotal rows: each sheet ends with a row whose
        # amount is the SUM of all members (≈R90k+). A single gap-cover premium
        # never exceeds a few hundred rand, so cap individual rows at R5,000.
        # Also drop any row explicitly labelled total/grand in name or pno fields.
        MAX_PREMIUM = 5000.0
        label_blob = (out['BCX_Name'].astype(str).str.lower() + ' '
                      + out['BCX_PersonnelNo'].astype(str).str.lower())
        is_total_label = label_blob.str.contains('total') | label_blob.str.contains('grand')
        out = out[(out['Amount_Paid'].abs() > 0)
                  & (out['Amount_Paid'].abs() <= MAX_PREMIUM)
                  & (~is_total_label)]
        frames.append(out)

    if not frames:
        result = pd.DataFrame(columns=['Period', 'PeriodLabel', 'BCX_PersonnelNo',
                                       'BCX_IDNumber', 'BCX_Name', 'Amount_Paid',
                                       '_pno', '_id'])
    else:
        result = pd.concat(frames, ignore_index=True)
    result.attrs['skipped_sheets'] = skipped
    return result

# ══════════════════════════════════════════════════════════════════════════════
#  Matching engine – per member, per month
# ══════════════════════════════════════════════════════════════════════════════
TOLERANCE = 1.0  # rand tolerance for amount matching

NEVER_ACTIVE = {'nottakenup', 'ntu', 'pendingincept', 'pending', 'declined',
                'notincepted', 'quote', 'quoted'}

def _status_key(status):
    return re.sub(r'[^a-z]', '', str(status).lower())

def run_reconciliation(
    crm: pd.DataFrame, bcx: pd.DataFrame, premium_rates: dict
) -> pd.DataFrame:
    """
    For each policy and each billing month present in the BCX workbook:
      - decide if the policy was active that month (inception ≤ month ≤ cancellation)
      - expect that year's premium rate
      - match against that month's payment schedule (Personnel No, then SA ID)
      - flag MATCHED_OK / MATCHED_BY_ID / WRONG_AMOUNT / MISSING / OVERPAID_INACTIVE
    """
    results = []
    if len(bcx) == 0:
        return pd.DataFrame(results)

    # Billing periods, sorted ascending
    period_rows = bcx[['Period', 'PeriodLabel']].drop_duplicates()
    periods = sorted(period_rows['Period'].tolist())
    label_of = dict(zip(period_rows['Period'], period_rows['PeriodLabel']))

    period_bounds = {}
    for p in periods:
        y, m = int(p[:4]), int(p[5:7])
        start = pd.Timestamp(y, m, 1)
        end = pd.Timestamp(y, m, calendar.monthrange(y, m)[1])
        period_bounds[p] = (start, end, y)

    # Payment lookup indexes
    pno_idx = defaultdict(list)   # (period, pno) -> [row positions]
    id_idx = defaultdict(list)    # (period, id)  -> [row positions]
    amount = {}
    bcx_reset = bcx.reset_index(drop=True)
    for pos, row in bcx_reset.iterrows():
        amount[pos] = row['Amount_Paid']
        if row['_pno']:
            pno_idx[(row['Period'], row['_pno'])].append(pos)
        if row['_id'] and len(row['_id']) == 13:
            id_idx[(row['Period'], row['_id'])].append(pos)
    consumed = set()

    def claim_payment(period, pno, id_):
        for pos in pno_idx.get((period, pno), []):
            if pos not in consumed:
                consumed.add(pos)
                return pos, 'PERSONNEL_NO'
        if id_ and len(id_) == 13:
            for pos in id_idx.get((period, id_), []):
                if pos not in consumed:
                    consumed.add(pos)
                    return pos, 'ID_NUMBER'
        return None, None

    # ── Walk every policy across every period ─────────────────────────────────
    for _, crm_row in crm.iterrows():
        pno = crm_row['_pno']
        id_ = crm_row['_id']
        skey = _status_key(crm_row.get('Status', ''))
        never_active = skey in NEVER_ACTIVE
        inception = crm_row['_inception']
        cancellation = crm_row['_cancellation']

        base = {
            'PolicyNumber': crm_row.get('PolicyNumber', ''),
            'PersonnelNo':  crm_row.get('PersonnelNo', ''),
            'IDNumber':     crm_row.get('IDNumber', ''),
            'MemberName':   crm_row.get('MemberName', ''),
            'Plan':         crm_row.get('Plan', ''),
            'Status':       crm_row.get('Status', ''),
            'InceptionDate':    '' if pd.isna(inception) else inception.strftime('%Y-%m-%d'),
            'CancellationDate': '' if pd.isna(cancellation) else cancellation.strftime('%Y-%m-%d'),
        }

        for p in periods:
            start, end, year = period_bounds[p]
            # Active if incepted on/before month-end and not cancelled before month-start
            active = (
                not never_active
                and not pd.isna(inception)
                and inception <= end
                and (pd.isna(cancellation) or cancellation >= start)
            )
            pos, match_type = claim_payment(p, pno, id_)
            paid = amount[pos] if pos is not None else 0.0
            expected = rate_for_year(year, premium_rates) if active else 0.0

            if active and pos is not None:
                variance = round(paid - expected, 2)
                if abs(variance) <= TOLERANCE:
                    flag = 'MATCHED_OK' if match_type == 'PERSONNEL_NO' else 'MATCHED_BY_ID'
                else:
                    flag = 'WRONG_AMOUNT'
            elif active and pos is None:
                variance = round(-expected, 2)
                flag = 'MISSING'
                match_type = 'NO_MATCH'
            elif (not active) and pos is not None:
                variance = round(paid, 2)
                flag = 'OVERPAID_INACTIVE'
            else:
                # Not active and not paid → nothing to reconcile this month
                continue

            results.append({
                **base,
                'Period': p,
                'PeriodLabel': label_of[p],
                'Expected_Premium': expected,
                'Amount_Paid': paid,
                'Variance': variance,
                'Match_Type': match_type,
                'Flag': flag,
            })

    # ── Payments never claimed by any policy → not found in CRM ───────────────
    for pos, row in bcx_reset.iterrows():
        if pos in consumed:
            continue
        results.append({
            'PolicyNumber': '', 'PersonnelNo': row['_pno'], 'IDNumber': row['_id'],
            'MemberName': row['BCX_Name'] or 'UNMATCHED IN CRM', 'Plan': '',
            'Status': 'Not in CRM', 'InceptionDate': '', 'CancellationDate': '',
            'Period': row['Period'], 'PeriodLabel': row['PeriodLabel'],
            'Expected_Premium': 0.0, 'Amount_Paid': row['Amount_Paid'],
            'Variance': round(row['Amount_Paid'], 2),
            'Match_Type': 'NO_MATCH', 'Flag': 'OVERPAID_INACTIVE',
        })

    df = pd.DataFrame(results)
    if len(df) > 0:
        df = df.sort_values(['Period', 'Flag', 'MemberName']).reset_index(drop=True)
    return df

def build_period_summary(df: pd.DataFrame) -> pd.DataFrame:
    """One row per billing month: expected, paid, arrears and flag counts."""
    if len(df) == 0:
        return pd.DataFrame()
    g = df.groupby(['Period', 'PeriodLabel'])
    out = g.agg(
        Expected=('Expected_Premium', 'sum'),
        Paid=('Amount_Paid', 'sum'),
    ).reset_index()
    out['Arrears'] = out['Expected'] - out['Paid']
    for flag in ['MATCHED_OK', 'MATCHED_BY_ID', 'WRONG_AMOUNT', 'MISSING', 'OVERPAID_INACTIVE']:
        counts = df[df['Flag'] == flag].groupby('Period').size()
        out[flag] = out['Period'].map(counts).fillna(0).astype(int)
    out = out.sort_values('Period').reset_index(drop=True)
    return out

# ══════════════════════════════════════════════════════════════════════════════
#  Excel output builder
# ══════════════════════════════════════════════════════════════════════════════
def make_fill(hex_color):
    return PatternFill(fill_type='solid', fgColor=hex_color)

def make_border(color='CCCCCC'):
    s = Side(style='thin', color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def style_header_row(ws, row_num, col_count, bg=DARK_BLUE, fg=WHITE):
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.fill = make_fill(bg)
        cell.font = Font(bold=True, color=fg, name='Calibri', size=10)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = make_border(DARK_BLUE)

def style_data_rows(ws, start_row, end_row, col_count):
    for row in range(start_row, end_row + 1):
        alt = (row - start_row) % 2 == 1
        for col in range(1, col_count + 1):
            cell = ws.cell(row=row, column=col)
            cell.fill = make_fill(LIGHT_GREY if alt else WHITE)
            cell.font = Font(name='Calibri', size=9)
            cell.alignment = Alignment(vertical='center')
            cell.border = make_border()

def flag_colour(flag):
    return {
        'MATCHED_OK':        GREEN_FILL,
        'MATCHED_BY_ID':     CYAN_FILL,
        'OVERPAID_INACTIVE': RED_FILL,
        'MISSING':           YELLOW_FILL,
        'WRONG_AMOUNT':      ORANGE_FILL,
    }.get(flag, WHITE)

def auto_width(ws, min_w=8, max_w=40):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                max_len = max(max_len, len(str(cell.value or '')))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_w, max(min_w, max_len + 2))

def write_sheet(ws, df, title_text, col_widths=None):
    """Write a DataFrame to a worksheet with Stratum formatting."""
    ws.cell(row=1, column=1).value = title_text
    ws.cell(row=1, column=1).font = Font(bold=True, color=DARK_BLUE, name='Calibri', size=13)
    ws.cell(row=1, column=1).alignment = Alignment(horizontal='left')
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(df.columns), 1))
    ws.row_dimensions[1].height = 22

    for ci, col in enumerate(df.columns, 1):
        ws.cell(row=2, column=ci).value = col
    style_header_row(ws, 2, len(df.columns))
    ws.row_dimensions[2].height = 18

    for ri, (_, row) in enumerate(df.iterrows(), 3):
        for ci, col in enumerate(df.columns, 1):
            ws.cell(row=ri, column=ci).value = row[col]
        ws.row_dimensions[ri].height = 15

    if 'Flag' in df.columns:
        for ri, (_, row) in enumerate(df.iterrows(), 3):
            fill_hex = flag_colour(str(row.get('Flag', '')))
            for ci in range(1, len(df.columns) + 1):
                ws.cell(row=ri, column=ci).fill = make_fill(fill_hex)
                ws.cell(row=ri, column=ci).font = Font(name='Calibri', size=9)
                ws.cell(row=ri, column=ci).alignment = Alignment(vertical='center')
                ws.cell(row=ri, column=ci).border = make_border()
    else:
        style_data_rows(ws, 3, 2 + len(df), len(df.columns))

    ws.freeze_panes = 'A3'
    if len(df) > 0:
        ws.auto_filter.ref = f"A2:{get_column_letter(len(df.columns))}2"
    if col_widths:
        for ci, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = w
    else:
        auto_width(ws)


def build_summary_sheet(ws, df, period_summary, egs_name):
    """Executive Summary sheet."""
    ws.column_dimensions['A'].width = 35
    ws.column_dimensions['B'].width = 22

    period_range = ''
    if len(period_summary) > 0:
        period_range = f"{period_summary.iloc[0]['PeriodLabel']} – {period_summary.iloc[-1]['PeriodLabel']}"

    ws.cell(row=1, column=1).value = f'{egs_name} – Stratum Billings Reconciliation Summary'
    ws.cell(row=1, column=1).font = Font(bold=True, color=WHITE, name='Calibri', size=14)
    ws.cell(row=1, column=1).fill = make_fill(DARK_BLUE)
    ws.cell(row=1, column=1).alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells('A1:B1')
    ws.row_dimensions[1].height = 28

    ws.cell(row=2, column=1).value = f'Stratum Benefits (Pty) Ltd  |  Period: {period_range}  |  {len(period_summary)} months'
    ws.cell(row=2, column=1).font = Font(italic=True, color=MID_BLUE, name='Calibri', size=10)
    ws.merge_cells('A2:B2')
    ws.row_dimensions[2].height = 18

    rows = [
        ('FINANCIAL SUMMARY (ALL MONTHS)', None, DARK_BLUE),
        ('Total Expected Premium', f"R {df['Expected_Premium'].sum():,.0f}", None),
        ('Total Paid per EGS Schedule', f"R {df['Amount_Paid'].sum():,.0f}", None),
        ('Net Arrears',            f"R {(df['Expected_Premium'].sum() - df['Amount_Paid'].sum()):,.0f}", None),
        (None, None, None),
        ('MATCH RESULTS (member-months)', None, DARK_BLUE),
        ('Total Reconciled Lines', len(df), None),
        ('Matched OK',             len(df[df['Flag'] == 'MATCHED_OK']), None),
        ('Matched by ID Number',   len(df[df['Flag'] == 'MATCHED_BY_ID']), None),
        ('Overpaid Inactive',      len(df[df['Flag'] == 'OVERPAID_INACTIVE']), None),
        ('Missing Members',        len(df[df['Flag'] == 'MISSING']), None),
        ('Wrong Amount',           len(df[df['Flag'] == 'WRONG_AMOUNT']), None),
        (None, None, None),
        ('ARREARS DETAIL', None, DARK_BLUE),
        ('Overpaid (to credit)',   f"R {abs(df[df['Flag'] == 'OVERPAID_INACTIVE']['Amount_Paid'].sum()):,.0f}", None),
        ('Missing (to collect)',   f"R {abs(df[df['Flag'] == 'MISSING']['Variance'].sum()):,.0f}", None),
    ]

    for i, (label, val, section_color) in enumerate(rows, 4):
        if label is None:
            ws.row_dimensions[i].height = 8
            continue
        cell_a = ws.cell(row=i, column=1)
        cell_b = ws.cell(row=i, column=2)
        if section_color:
            cell_a.value = label
            cell_a.font = Font(bold=True, color=WHITE, name='Calibri', size=10)
            cell_a.fill = make_fill(MID_BLUE)
            cell_a.alignment = Alignment(vertical='center')
            ws.merge_cells(f'A{i}:B{i}')
        else:
            cell_a.value = label
            cell_a.font = Font(name='Calibri', size=10)
            cell_a.fill = make_fill(PALE_BLUE if (i % 2 == 0) else WHITE)
            cell_b.value = val
            cell_b.font = Font(bold=True, name='Calibri', size=10, color=DARK_BLUE)
            cell_b.fill = make_fill(PALE_BLUE if (i % 2 == 0) else WHITE)
            cell_b.alignment = Alignment(horizontal='right', vertical='center')
            for cell in (cell_a, cell_b):
                cell.border = make_border(LIGHT_BLUE)
        ws.row_dimensions[i].height = 18

    legend_start = len(rows) + 6
    ws.cell(row=legend_start, column=1).value = 'FLAG LEGEND'
    ws.cell(row=legend_start, column=1).font = Font(bold=True, color=WHITE, name='Calibri', size=10)
    ws.cell(row=legend_start, column=1).fill = make_fill(MID_BLUE)
    ws.merge_cells(f'A{legend_start}:B{legend_start}')
    legend_data = [
        ('MATCHED_OK',        'Correct member, correct amount', GREEN_FILL),
        ('MATCHED_BY_ID',     'Matched via ID fallback, correct amount', CYAN_FILL),
        ('OVERPAID_INACTIVE', 'Payment received for cancelled / not-active member', RED_FILL),
        ('MISSING',           'Active member with no payment that month', YELLOW_FILL),
        ('WRONG_AMOUNT',      'Matched but incorrect premium amount', ORANGE_FILL),
    ]
    for j, (flag, desc, fill) in enumerate(legend_data, legend_start + 1):
        ca = ws.cell(row=j, column=1, value=flag)
        cb = ws.cell(row=j, column=2, value=desc)
        for c in (ca, cb):
            c.fill = make_fill(fill)
            c.font = Font(name='Calibri', size=9)
            c.border = make_border()
        ws.row_dimensions[j].height = 16


def write_period_sheet(ws, period_summary, egs_name):
    """By-Period sheet: expected vs paid per billing month."""
    disp = period_summary.copy()
    disp = disp.rename(columns={'PeriodLabel': 'Month'})
    disp = disp[['Month', 'Expected', 'Paid', 'Arrears',
                 'MATCHED_OK', 'MATCHED_BY_ID', 'WRONG_AMOUNT', 'MISSING', 'OVERPAID_INACTIVE']]
    write_sheet(ws, disp, f'{egs_name} – Monthly Comparison')
    # Totals row
    total_row = ws.max_row + 1
    ws.cell(row=total_row, column=1).value = 'TOTAL'
    for ci, col in enumerate(disp.columns, 1):
        if col in ('Expected', 'Paid', 'Arrears'):
            ws.cell(row=total_row, column=ci).value = float(disp[col].sum())
            ws.cell(row=total_row, column=ci).number_format = '#,##0.00'
        elif col in ('MATCHED_OK', 'MATCHED_BY_ID', 'WRONG_AMOUNT', 'MISSING', 'OVERPAID_INACTIVE'):
            ws.cell(row=total_row, column=ci).value = int(disp[col].sum())
    for ci in range(1, len(disp.columns) + 1):
        ws.cell(row=total_row, column=ci).font = Font(bold=True, color=WHITE, name='Calibri', size=10)
        ws.cell(row=total_row, column=ci).fill = make_fill(DARK_BLUE)


DISPLAY_COLS = ['Period', 'PeriodLabel', 'PolicyNumber', 'PersonnelNo', 'IDNumber',
                'MemberName', 'Plan', 'Status', 'InceptionDate', 'CancellationDate',
                'Expected_Premium', 'Amount_Paid', 'Variance', 'Match_Type', 'Flag']

def export_to_excel(
    df: pd.DataFrame, period_summary: pd.DataFrame, egs_name: str
) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)

    cols = [c for c in DISPLAY_COLS if c in df.columns]

    ws1 = wb.create_sheet('Summary')
    build_summary_sheet(ws1, df, period_summary, egs_name)

    ws_p = wb.create_sheet('By Month')
    if len(period_summary) > 0:
        write_period_sheet(ws_p, period_summary, egs_name)
    else:
        ws_p.cell(row=1, column=1).value = 'No billing periods detected.'

    ws2 = wb.create_sheet('Full Detail')
    write_sheet(ws2, df[cols], f'{egs_name} – Full Detail (every member, every month)')

    disc = df[df['Flag'].isin(['OVERPAID_INACTIVE', 'WRONG_AMOUNT'])].copy()
    ws3 = wb.create_sheet('Discrepancies')
    if len(disc) > 0:
        write_sheet(ws3, disc[cols], f'{egs_name} – Discrepancies (Overpaid + Wrong Amount)')
    else:
        ws3.cell(row=1, column=1).value = 'No discrepancies found.'

    overpaid = df[df['Flag'] == 'OVERPAID_INACTIVE'].copy()
    ws4 = wb.create_sheet('Overpaid Inactive')
    if len(overpaid) > 0:
        write_sheet(ws4, overpaid[cols], f'{egs_name} – Overpaid / Inactive (paid but not active)')
        total_row = ws4.max_row + 1
        ws4.cell(row=total_row, column=1).value = 'TOTAL'
        ws4.cell(row=total_row, column=1).font = Font(bold=True, color=WHITE, name='Calibri', size=10)
        ws4.cell(row=total_row, column=1).fill = make_fill(DARK_BLUE)
        amt_col = cols.index('Amount_Paid') + 1
        ws4.cell(row=total_row, column=amt_col).value = overpaid['Amount_Paid'].sum()
        ws4.cell(row=total_row, column=amt_col).font = Font(bold=True, color=WHITE, name='Calibri', size=10)
        ws4.cell(row=total_row, column=amt_col).fill = make_fill(DARK_BLUE)
        ws4.cell(row=total_row, column=amt_col).number_format = '#,##0.00'
    else:
        ws4.cell(row=1, column=1).value = 'No overpaid / inactive payments found.'

    missing = df[df['Flag'] == 'MISSING'].copy()
    ws5 = wb.create_sheet('Missing Members')
    if len(missing) > 0:
        write_sheet(ws5, missing[cols], f'{egs_name} – Missing (active, no payment that month)')
        total_row = ws5.max_row + 1
        ws5.cell(row=total_row, column=1).value = 'TOTAL OUTSTANDING'
        ws5.cell(row=total_row, column=1).font = Font(bold=True, color=WHITE, name='Calibri', size=10)
        ws5.cell(row=total_row, column=1).fill = make_fill(DARK_BLUE)
        exp_col = cols.index('Expected_Premium') + 1
        ws5.cell(row=total_row, column=exp_col).value = missing['Expected_Premium'].sum()
        ws5.cell(row=total_row, column=exp_col).font = Font(bold=True, color=WHITE, name='Calibri', size=10)
        ws5.cell(row=total_row, column=exp_col).fill = make_fill(DARK_BLUE)
        ws5.cell(row=total_row, column=exp_col).number_format = '#,##0.00'
    else:
        ws5.cell(row=1, column=1).value = 'No missing members found.'

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ══════════════════════════════════════════════════════════════════════════════
#  STREAMLIT UI
# ══════════════════════════════════════════════════════════════════════════════
st.set_page_config(
    page_title='Stratum Billings Recon Tool',
    page_icon='➕',
    layout='wide',
    initial_sidebar_state='expanded',
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Lato:ital,wght@0,300;0,400;0,700;0,900;1,400&family=Titillium+Web:wght@400;600;700;900&display=swap');

    /* Base typography – Lato body, Titillium headings (Arial fallback offline) */
    html, body, [class*="css"], .stMarkdown, .stMetric, p, span, div, label, input, button {
        font-family: 'Lato', Arial, sans-serif;
    }
    h1, h2, h3, h4 { font-family: 'Titillium Web', 'Lato', Arial, sans-serif; }
    .stApp { background: #FBFAF8; }

    /* Hero header – corporate dark grey with orange Gap Cover accent */
    .main-header {
        background: #3D3935; color: #fff;
        padding: 26px 30px; border-radius: 14px; margin-bottom: 22px;
        position: relative; overflow: hidden;
        box-shadow: 0 4px 14px rgba(45,40,35,.10);
    }
    .main-header::after {
        content:""; position:absolute; right:-70px; top:-70px;
        width:230px; height:230px; border:46px solid #FF6A13; border-radius:50%; opacity:.10;
    }
    .main-header .brand {
        display:flex; align-items:center; gap:.5ch;
        font-family:'Lato',Arial,sans-serif; font-weight:300; font-size:15px;
        letter-spacing:.02em; color:#fff; margin-bottom:14px;
    }
    .main-header .brand b { font-weight:700; }
    .main-header .brand .mark {
        position:relative; width:17px; height:17px; border:2.5px solid #FF6A13;
        border-radius:50%; display:inline-block; margin-right:5px;
    }
    .main-header .brand .mark::before, .main-header .brand .mark::after {
        content:""; position:absolute; background:#FF6A13; left:50%; top:50%;
        transform:translate(-50%,-50%);
    }
    .main-header .brand .mark::before { width:8px; height:2.5px; }
    .main-header .brand .mark::after  { width:2.5px; height:8px; }
    .main-header h1 { color:#fff; margin:0; font-size:30px; font-weight:900; letter-spacing:-.01em; }
    .main-header h1 em { font-style:normal; color:#FF6A13; }
    .main-header p  { color:#cfc9c2; margin:6px 0 0 0; font-size:13.5px; }
    .main-header .tab {
        display:inline-block; margin-top:14px; font-family:'Titillium Web','Lato',sans-serif;
        font-weight:700; font-size:11px; letter-spacing:.12em; color:#fff;
        background:#FF6A13; padding:4px 12px; border-radius:4px;
    }

    /* Metric cards – warm white with orange value */
    .metric-card {
        background:#fff; border:1px solid #E7E3DD; border-radius:14px;
        padding:16px; text-align:center; box-shadow:0 1px 2px rgba(45,40,35,.06);
    }
    .metric-value { font-size:26px; font-weight:900; color:#3D3935; font-family:'Titillium Web','Lato',sans-serif; }
    .metric-label { font-size:11px; color:#7C878E; margin-top:2px; letter-spacing:.04em; }

    /* Buttons – Gap Cover orange */
    .stButton>button, .stDownloadButton>button {
        background:#FF6A13; color:#fff; border:none; border-radius:8px;
        font-weight:700; font-family:'Lato',Arial,sans-serif; letter-spacing:.02em;
        transition:background .18s;
    }
    .stButton>button:hover, .stDownloadButton>button:hover { background:#E55A00; color:#fff; }

    /* Eyebrow rule under section headings */
    h3 { color:#3D3935; }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="main-header">
    <div class="brand"><span class="mark"></span>Stratum<b>Benefits</b></div>
    <h1>Stratum <em>Billings</em> Recon Tool</h1>
    <p>Month-by-month reconciliation &nbsp;&bull;&nbsp; Personnel No + SA ID matching</p>
    <span class="tab">BILLINGS</span>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown('### 📋 How to Use')
    st.markdown("""
1. Upload the **Stratum CRM export** (CSV or Excel)
2. Upload the **EGS payment schedule** workbook (one sheet per month)
3. Click **Run Reconciliation**
4. Review the per-month results and download the Excel output
""")
    st.markdown('---')
    st.markdown('### 💰 Premium Rates')
    st.caption('Enter the applicable rate for this EGS reconciliation.')
    premium_rates = {}
    for year in RATE_YEARS:
        premium_rates[year] = st.number_input(
            str(year), min_value=0.0,
            value=float(DEFAULT_PREMIUM_RATES.get(year, 0.0)),
            step=1.0, format='%.2f', key=f'premium_rate_{year}',
        )
    st.markdown('---')
    st.markdown('### 🏷️ Flag Legend')
    st.markdown("""
- 🟢 **MATCHED_OK** – Correct member, correct amount
- 🔵 **MATCHED_BY_ID** – ID fallback, correct amount
- 🔴 **OVERPAID_INACTIVE** – Paid but not active that month
- 🟡 **MISSING** – Active, no payment that month
- 🟠 **WRONG_AMOUNT** – Matched, wrong premium
""")

col1, col2 = st.columns(2)
with col1:
    st.markdown('#### 📂 Stratum CRM Export')
    crm_file = st.file_uploader(
        'Upload CRM member list (CSV semicolon-delimited, or Excel .xlsx/.xls)',
        type=['csv', 'txt', 'xlsx', 'xls'], key='crm')
with col2:
    st.markdown('#### 📂 EGS Payment Schedule')
    bcx_file = st.file_uploader(
        'Upload EGS payment schedule workbook (Excel .xlsx or .xls)',
        type=['xlsx', 'xls'], key='bcx')

suggested_egs = derive_egs_name(getattr(bcx_file, 'name', ''))
egs_name = st.text_input(
    'EGS / company name', value=suggested_egs,
    help='Derived from the payment-schedule filename. You can correct it before running.',
)

st.markdown('---')

if st.button('▶  Run Reconciliation', use_container_width=True):
    if not crm_file or not bcx_file:
        st.error('Please upload both files before running the reconciliation.')
    elif not egs_name.strip():
        st.error('Please enter the EGS / company name before running the reconciliation.')
    else:
        with st.spinner('Loading CRM data...'):
            try:
                crm_df = load_crm(crm_file)
                st.success(f'CRM loaded: {len(crm_df):,} policies')
            except Exception as e:
                st.error(f'Error loading CRM file: {e}')
                st.stop()

        with st.spinner('Loading EGS payment schedule (all monthly sheets)...'):
            try:
                bcx_df = load_bcx(bcx_file)
                if len(bcx_df) == 0:
                    st.error(
                        '⚠️ No payment rows were loaded. The tool could not find any '
                        'monthly sheets with a recognisable month/year name, or no '
                        'amount column was detected.\n\n'
                        '- Sheet names should contain a month and year, e.g. "Dec 2024".\n'
                        '- Each sheet needs an amount column (e.g. "Premium", "Amount").'
                    )
                    st.stop()
                n_periods = bcx_df['Period'].nunique()
                st.success(f'{egs_name} loaded: {len(bcx_df):,} payment rows across {n_periods} months')
                skipped = bcx_df.attrs.get('skipped_sheets', [])
                months_found = (bcx_df[['Period', 'PeriodLabel']].drop_duplicates()
                                .sort_values('Period')['PeriodLabel'].tolist())
                with st.expander('Billing months detected – click to verify'):
                    st.write('**Months reconciled:** ' + ', '.join(months_found))
                    if skipped:
                        st.write('**Sheets skipped (no month/year in name):** ' + ', '.join(skipped))
            except Exception as e:
                st.error(f'Error loading EGS payment schedule: {e}')
                st.stop()

        with st.spinner('Reconciling every member against every month...'):
            try:
                result_df = run_reconciliation(crm_df, bcx_df, premium_rates)
                st.success(f'Reconciliation complete: {len(result_df):,} member-month lines')
            except Exception as e:
                st.error(f'Error during reconciliation: {e}')
                st.stop()

        if len(result_df) == 0 or 'Expected_Premium' not in result_df.columns:
            st.warning('No results to display. Check that both files loaded correctly.')
            st.stop()

        period_summary = build_period_summary(result_df)

        # ── KPI metrics ───────────────────────────────────────────────────────
        st.markdown(f'### 📊 {egs_name} Results Summary (all months)')
        total_expected = result_df['Expected_Premium'].sum()
        total_paid     = result_df['Amount_Paid'].sum()
        net_arrears    = total_expected - total_paid

        c1, c2, c3, c4, c5 = st.columns(5)
        c1.markdown(f'<div class="metric-card"><div class="metric-value">R {total_expected:,.0f}</div><div class="metric-label">Total Expected</div></div>', unsafe_allow_html=True)
        c2.markdown(f'<div class="metric-card"><div class="metric-value">R {total_paid:,.0f}</div><div class="metric-label">Total Paid</div></div>', unsafe_allow_html=True)
        c3.markdown(f'<div class="metric-card"><div class="metric-value" style="color:#E1140A">R {net_arrears:,.0f}</div><div class="metric-label">Net Arrears</div></div>', unsafe_allow_html=True)
        match_ok = len(result_df[result_df['Flag'].isin(['MATCHED_OK', 'MATCHED_BY_ID'])])
        c4.markdown(f'<div class="metric-card"><div class="metric-value" style="color:#008330">{match_ok:,}</div><div class="metric-label">Matched OK</div></div>', unsafe_allow_html=True)
        missing_n = len(result_df[result_df['Flag'] == 'MISSING'])
        c5.markdown(f'<div class="metric-card"><div class="metric-value" style="color:#CF9112">{missing_n:,}</div><div class="metric-label">Missing (member-months)</div></div>', unsafe_allow_html=True)

        st.markdown('')
        flag_counts = result_df['Flag'].value_counts()
        st.markdown('#### Flag Breakdown')
        fc = st.columns(5)
        for col_ui, flag, label in [
            (fc[0], 'MATCHED_OK', '🟢 Matched OK'),
            (fc[1], 'MATCHED_BY_ID', '🔵 Matched by ID'),
            (fc[2], 'OVERPAID_INACTIVE', '🔴 Overpaid Inactive'),
            (fc[3], 'MISSING', '🟡 Missing'),
            (fc[4], 'WRONG_AMOUNT', '🟠 Wrong Amount'),
        ]:
            col_ui.metric(label, int(flag_counts.get(flag, 0)))

        st.markdown('---')

        # ── Per-month breakdown (answers the ~R100k/month sanity check) ────────
        st.markdown(f'### 📅 {egs_name} – By Billing Month')
        pretty = period_summary.copy()
        pretty = pretty.rename(columns={'PeriodLabel': 'Month'})
        show_cols = ['Month', 'Expected', 'Paid', 'Arrears', 'MATCHED_OK',
                     'MATCHED_BY_ID', 'WRONG_AMOUNT', 'MISSING', 'OVERPAID_INACTIVE']
        st.dataframe(pretty[show_cols].style.format(
            {'Expected': 'R {:,.0f}', 'Paid': 'R {:,.0f}', 'Arrears': 'R {:,.0f}'}),
            use_container_width=True, height=min(60 + 35 * len(pretty), 460))

        st.markdown('---')

        # ── Detail tabs ────────────────────────────────────────────────────────
        tab1, tab2, tab3, tab4 = st.tabs(
            ['📋 Full Detail', '⚠️ Discrepancies', '🔴 Overpaid Inactive', '🟡 Missing Members'])
        ui_cols = [c for c in ['PeriodLabel', 'PolicyNumber', 'PersonnelNo', 'MemberName',
                               'Status', 'InceptionDate', 'CancellationDate',
                               'Expected_Premium', 'Amount_Paid', 'Variance', 'Match_Type', 'Flag']
                   if c in result_df.columns]
        with tab1:
            st.dataframe(result_df[ui_cols], use_container_width=True, height=420)
        with tab2:
            disc = result_df[result_df['Flag'].isin(['OVERPAID_INACTIVE', 'WRONG_AMOUNT'])]
            st.dataframe(disc[ui_cols], use_container_width=True, height=420)
            if len(disc):
                st.info(f'{len(disc):,} lines | Total variance: R {disc["Variance"].sum():,.2f}')
        with tab3:
            oi = result_df[result_df['Flag'] == 'OVERPAID_INACTIVE']
            st.dataframe(oi[ui_cols], use_container_width=True, height=420)
            if len(oi):
                st.info(f'{len(oi):,} lines | Total overpaid: R {oi["Amount_Paid"].sum():,.2f}')
        with tab4:
            miss = result_df[result_df['Flag'] == 'MISSING']
            st.dataframe(miss[ui_cols], use_container_width=True, height=420)
            if len(miss):
                st.info(f'{len(miss):,} lines | Total outstanding: R {miss["Expected_Premium"].sum():,.2f}')

        st.markdown('---')
        st.markdown('### 💾 Download Results')
        with st.spinner('Generating formatted Excel workbook...'):
            excel_bytes = export_to_excel(result_df, period_summary, egs_name)
        st.download_button(
            label='⬇  Download Stratum Billings Recon Results (Excel)',
            data=excel_bytes,
            file_name=f'{re.sub(r"[^A-Za-z0-9_-]+", "_", egs_name).strip("_")}_Stratum_Billings_Recon_Results.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            use_container_width=True,
        )

else:
    st.info('👆 Upload both files above, then click **Run Reconciliation** to begin.')
    st.markdown("""
---
#### About this Tool

This tool reconciles the **Stratum CRM member list** against an **EGS monthly payment
schedule workbook** — **one sheet per billing month**.

For every policy and every month in the workbook, the tool:
1. Decides whether the policy was **active that month** (inception date → cancellation date).
2. Expects the **premium rate entered for that billing year**.
3. Matches the payment in **that month's schedule** by Personnel Number, then SA ID number.
4. Flags the line as Matched, Wrong Amount, Missing, or Overpaid/Inactive.

**Output:** a workbook with a Summary, a **By Month** breakdown, the full member-by-month
detail, and focused Discrepancy / Overpaid / Missing sheets.
""")
