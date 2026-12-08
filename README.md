# Stratum Billings tools

Tools for the Stratum Benefits Billings department.

| Folder | Tool | Used by |
|---|---|---|
| `recon/` | **Stratum Billings Recon Tool** – reconciles the CRM member list against an employer (EGS) payment schedule, month by month. Streamlit app, packaged as a Windows .exe with PyInstaller (`recon_tool.spec`). | Billings specialists |
| `dashboard/` | **BOCC Dashboard** – one self-contained HTML page. Upload the Billing Tracker and the OWLS Daily Report to get overdue lists, workload, balance risk and a daily Excel export. | Natascha and the billing team |
| `tests/` | Regression tests (synthetic data only). | Developers |

## Build the dashboard
```
cd dashboard
python build_dashboard.py "December 2026"            # writes "BOCC Dashboard - December 2026.html"
```
SheetJS is vendored in `dashboard/vendor/` so the build works offline.

## Run the tests
```
python -m pytest tests/test_recon.py
python dashboard/build_dashboard.py "Test" /tmp/dash.html && node tests/dashboard_rules.test.mjs /tmp/dash.html
```

## Business rules
See `CHANGES.md` and the **Rules** sheet in the dashboard export. Expected premium is one rate per year (agreed Dec 2026).

**Do not commit member data.** `.gitignore` blocks Excel, CSV and email files.
