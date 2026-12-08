"""Tests for the Recon Tool matching engine (synthetic data only – no member data in the repo).
Run:  python -m pytest tests/test_recon.py
"""
import pathlib, sys, types
import pandas as pd
import pytest

SRC = pathlib.Path(__file__).resolve().parents[1] / 'recon' / 'recon_app.py'


@pytest.fixture(scope='module')
def eng():
    code = SRC.read_text(encoding='utf-8').split('#  STREAMLIT UI')[0]
    code = code.replace('import streamlit as st', '')
    mod = types.ModuleType('recon_engine')
    exec(compile(code, str(SRC), 'exec'), mod.__dict__)
    return mod


RATES = {2024: 227.0, 2025: 249.0, 2026: 274.0}


def crm(eng, rows):
    df = pd.DataFrame(rows, columns=['PolicyNumber', 'PersonnelNo', 'IDNumber', 'MemberName', 'Status',
                                     'InceptionDate', 'CancellationDate'])
    df['Plan'] = ''
    df['_pno'] = df['PersonnelNo'].apply(eng.normalise_pno)
    df['_id'] = df['IDNumber'].apply(eng.normalise_id)
    df['_inception'] = df['InceptionDate'].apply(eng.parse_date)
    df['_cancellation'] = df['CancellationDate'].apply(eng.parse_date)
    return df


def pay(eng, rows):
    out = []
    for period, pno, id_, amt in rows:
        y, m = int(period[:4]), int(period[5:7])
        out.append({'Period': period, 'PeriodLabel': f'{pd.Timestamp(y, m, 1):%b %Y}', 'BCX_PersonnelNo': pno,
                    'BCX_IDNumber': id_, 'BCX_Name': 'X', 'Amount_Paid': float(amt)})
    df = pd.DataFrame(out)
    df['_pno'] = df['BCX_PersonnelNo'].apply(eng.normalise_pno)
    df['_id'] = df['BCX_IDNumber'].apply(eng.normalise_id)
    return df


ID = '8001015009087'


def flags(df, policy=None):
    d = df if policy is None else df[df.PolicyNumber == policy]
    return dict(zip(d.Period, d.Flag))


def test_live_policy_gets_payment_before_old_cancelled_policy(eng):
    c = crm(eng, [('OLD', '100', ID, 'A', 'Cancelled', '2022-05-01', '2023-03-31'),
                  ('NEW', '100', ID, 'A', 'Live', '2024-02-01', '')])
    r = eng.run_reconciliation(c, pay(eng, [('2025-01', '100', ID, 249)]), RATES)
    assert flags(r, 'NEW') == {'2025-01': 'MATCHED_OK'}
    assert 'OLD' not in set(r.PolicyNumber)


def test_payment_for_cancelled_member_is_still_overpaid(eng):
    c = crm(eng, [('P1', '100', ID, 'A', 'Cancelled', '2022-05-01', '2024-06-30')])
    r = eng.run_reconciliation(c, pay(eng, [('2025-01', '100', ID, 249)]), RATES)
    assert flags(r) == {'2025-01': 'OVERPAID_INACTIVE'}


def test_catch_up_payment_covers_missed_month(eng):
    c = crm(eng, [('P1', '100', ID, 'A', 'Live', '2024-01-01', '')])
    # Dec 2024 is in the schedule (another member paid) but this member was skipped
    p = pay(eng, [('2024-12', '999', '', 227), ('2025-01', '100', ID, 476)])
    r = eng.run_reconciliation(c, p, RATES)
    assert flags(r, 'P1') == {'2024-12': 'PAID_IN_ARREARS', '2025-01': 'CATCH_UP_PAYMENT'}
    assert r[r.PolicyNumber == 'P1'].Variance.abs().sum() == 0
    # cash totals are unchanged
    assert r[r.PolicyNumber == 'P1'].Amount_Paid.sum() == 476


def test_partial_overpayment_stays_wrong_amount(eng):
    c = crm(eng, [('P1', '100', ID, 'A', 'Live', '2024-01-01', '')])
    p = pay(eng, [('2024-12', '999', '', 227), ('2025-01', '100', ID, 300)])
    r = eng.run_reconciliation(c, p, RATES)
    assert flags(r, 'P1') == {'2024-12': 'MISSING', '2025-01': 'WRONG_AMOUNT'}


def test_cancelled_status_without_date_is_inactive_and_noted(eng):
    c = crm(eng, [('P1', '100', ID, 'A', 'Cancelled', '2022-05-01', '')])
    r = eng.run_reconciliation(c, pay(eng, [('2025-01', '999', '', 249)]), RATES)
    assert 'P1' not in set(r.PolicyNumber)          # not expected to pay
    r2 = eng.run_reconciliation(c, pay(eng, [('2025-01', '999', '', 249)]), RATES,
                                inactive_status_without_date=False)
    assert flags(r2, 'P1') == {'2025-01': 'MISSING'}
    r3 = eng.run_reconciliation(c, pay(eng, [('2025-01', '100', ID, 249)]), RATES)
    assert 'no cancellation date' in r3[r3.PolicyNumber == 'P1'].Note.iloc[0]


@pytest.mark.parametrize('raw,expected', [
    ('2024-05-31', '2024-05-31'), ('2024/05/31', '2024-05-31'), ('2024-05-31 00:00:00', '2024-05-31'),
    ('03/04/2025', '2025-04-03'), ('31/01/2025', '2025-01-31'), ('', None), (None, None)])
def test_dates_are_day_first(eng, raw, expected):
    d = eng.parse_date(raw)
    assert (None if pd.isna(d) else d.strftime('%Y-%m-%d')) == expected


def test_excel_export_builds(eng):
    c = crm(eng, [('P1', '100', ID, 'A', 'Live', '2024-01-01', '')])
    p = pay(eng, [('2024-12', '999', '', 227), ('2025-01', '100', ID, 476)])
    r = eng.run_reconciliation(c, p, RATES)
    data = eng.export_to_excel(r, eng.build_period_summary(r), 'Test EGS')
    assert data[:2] == b'PK'


# ── Run history (Phase 3) ─────────────────────────────────────────────────────
def test_history_save_load_and_resolved(eng, tmp_path):
    import datetime as dt
    c = crm(eng, [('P1', '100', ID, 'A', 'Live', '2024-11-01', ''),
                  ('P2', '200', '', 'B', 'Live', '2024-11-01', '')])
    run1 = eng.run_reconciliation(c, pay(eng, [('2025-01', '200', '', 249), ('2025-02', '200', '', 249)]), RATES)
    assert eng.latest_history(tmp_path, 'BCX Gap Cover') == (None, None)
    eng.save_history(run1, tmp_path, 'BCX Gap Cover', when=dt.datetime(2026, 12, 1, 9, 0, 0))
    label, prev = eng.latest_history(tmp_path, 'BCX Gap Cover')
    assert label == '2026-12-01_090000'
    assert (tmp_path / 'BCX_Gap_Cover').is_dir()

    # P1 paid January (catch-up arrives); February still missing; P2 now gets a short payment
    run2 = eng.run_reconciliation(c, pay(eng, [('2025-01', '100', ID, 249), ('2025-01', '200', '', 249),
                                               ('2025-02', '200', '', 100)]), RATES)
    ch = eng.compare_with_previous(run2, prev)
    got = {(r.PolicyNumber, r.Period): r.Change for r in ch.itertuples()}
    assert got[('P1', '2025-01')] == 'Resolved'
    assert got[('P1', '2025-02')] == 'Still open'
    assert got[('P2', '2025-02')] == 'New issue'
    s = eng.summarise_changes(ch)
    assert s['resolved'] == 1 and s['resolved_rand'] == 249
    assert s['still_open'] == 1 and s['new'] == 1


def test_history_newest_file_wins(eng, tmp_path):
    import datetime as dt
    c = crm(eng, [('P1', '100', ID, 'A', 'Live', '2024-11-01', '')])
    r = eng.run_reconciliation(c, pay(eng, [('2025-01', '100', ID, 249)]), RATES)
    eng.save_history(r, tmp_path, 'X', when=dt.datetime(2026, 1, 1))
    eng.save_history(r, tmp_path, 'X', when=dt.datetime(2026, 3, 1))
    assert eng.latest_history(tmp_path, 'X')[0] == '2026-03-01_000000'


def test_compare_without_previous_is_empty(eng):
    c = crm(eng, [('P1', '100', ID, 'A', 'Live', '2024-11-01', '')])
    r = eng.run_reconciliation(c, pay(eng, [('2025-01', '100', ID, 249)]), RATES)
    assert len(eng.compare_with_previous(r, None)) == 0
    assert eng.summarise_changes(eng.compare_with_previous(r, None)) == {}
