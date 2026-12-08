"""
build_dashboard.py
Builds: BOCC Dashboard - <Month YYYY>.html  (default: December 2026)
Usage:  python build_dashboard.py ["Month YYYY"] [output.html]
A fully self-contained HTML dashboard — dual upload (Billing Tracker + OWLS),
specialist workload, overdue lists, mix charts, group balance table.
No Python / Node / internet required on Natascha's PC.
"""

import urllib.request, os, sys

HERE        = os.path.dirname(os.path.abspath(__file__))
RELEASE     = sys.argv[1] if len(sys.argv) > 1 else "December 2026"
OUTPUT_PATH = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, f"BOCC Dashboard - {RELEASE}.html")
XLSX_JS_URL = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"
LOGO_PATH   = next((p for p in (os.path.join(HERE, "assets", "stratum-logo.svg"),
                                os.path.join(HERE, "Billings Operations Control Centre", "assets", "stratum-logo.svg"))
                    if os.path.exists(p)), "")

# ── SheetJS ──────────────────────────────────────────────────────────────────
# Prefer the vendored copy (vendor/xlsx.full.min.js) so builds work offline and
# always embed the same library version; download only if it is missing.
VENDOR_JS = os.path.join(HERE, "vendor", "xlsx.full.min.js")
xlsx_js = None
if os.path.exists(VENDOR_JS):
    with open(VENDOR_JS, encoding="utf-8") as f:
        xlsx_js = f.read()
    print(f"Using vendored SheetJS ({len(xlsx_js):,} bytes)")
else:
  print("Downloading SheetJS…")
  try:
    with urllib.request.urlopen(
            urllib.request.Request(XLSX_JS_URL, headers={"User-Agent":"Mozilla/5.0"}),
            timeout=30) as r:
        xlsx_js = r.read().decode("utf-8")
    print(f"  {len(xlsx_js):,} bytes")
  except Exception as e:
    print(f"  WARN: {e} — will use CDN reference")
    xlsx_js = None

# ── Stratum logo ─────────────────────────────────────────────────────────────
try:
    with open(LOGO_PATH, encoding="utf-8") as f:
        logo_svg = f.read().strip()
    logo_svg = logo_svg.replace('<svg ', '<svg height="28" style="display:block" ')
    print("  Logo embedded.")
except Exception:
    logo_svg = ""
    print("  Logo not found — skipping.")

script_block = (f"<script>\n{xlsx_js}\n</script>" if xlsx_js
                else '<script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>')

# ── Team layer (notes, changes, trackers) – plain files injected as-is ─────────
def _src(name):
    with open(os.path.join(HERE, "src", name), encoding="utf-8") as f:
        return f.read()
team_css, team_js = _src("team.css"), _src("team.js")
team_html, team_changes_html = _src("team.html"), _src("team_changes.html")

# ── HTML ─────────────────────────────────────────────────────────────────────
HTML = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>BOCC Dashboard</title>
{script_block}
<style>
:root{{
  --blue:     #FE5E00;
  --blue2:    #C94B00;
  --bpale:    #FFF0E8;
  --green:    #70AD47; --gbg:#E2EFDA;
  --amber:    #FFC000; --abg:#FFF2CC;
  --red:      #C00000; --rbg:#FFCCCC;
  --orange:   #FE5E00;
  --dark:     #2C2C2C;
  --dark2:    #444444;
  --border:   #D0D0D0;
  --surface:  #ffffff;
  --soft:     #EFEFEF;
  --ink:      #2B2B2B;
  --muted:    #666666;
  --shadow:   0 2px 10px rgba(0,0,0,.10);
}}
*{{box-sizing:border-box;margin:0;padding:0;}}
body{{font-family:'Segoe UI',Tahoma,sans-serif;background:var(--soft);color:var(--ink);min-height:100vh;
      -webkit-font-smoothing:antialiased;}}

/* ── Header ── */
.hdr{{background:var(--dark);color:#fff;padding:12px 28px;display:flex;align-items:center;
      justify-content:space-between;box-shadow:0 3px 12px rgba(0,0,0,.3);position:sticky;top:0;z-index:200;
      border-top:4px solid var(--orange);}}
.hdr-brand{{display:flex;align-items:center;gap:14px;}}
.hdr-text h1{{font-size:17px;font-weight:700;letter-spacing:.3px;}}
.hdr-text p{{font-size:11px;opacity:.7;margin-top:1px;}}
.hdr-badge{{background:rgba(255,255,255,.15);border:1px solid rgba(255,255,255,.3);
            padding:5px 13px;border-radius:20px;font-size:11px;white-space:nowrap;}}

/* ── Upload zone ── */
.upload-row{{display:grid;grid-template-columns:1fr 1fr;gap:14px;padding:18px 28px 0;}}
.dz{{border:2px dashed var(--blue2);border-radius:10px;padding:22px 16px;text-align:center;
     background:#fff;cursor:pointer;transition:background .18s,border-color .18s;position:relative;}}
.dz:hover,.dz.over{{background:var(--bpale);border-color:var(--blue);}}
.dz.loaded{{border-color:var(--green);border-style:solid;}}
.dz-icon{{font-size:30px;line-height:1;}}
.dz-title{{font-size:13px;font-weight:700;color:var(--blue);margin-top:5px;}}
.dz-sub{{font-size:11px;color:var(--muted);margin-top:2px;}}
.dz-loaded{{font-size:11px;color:var(--green);font-weight:700;margin-top:4px;display:none;}}
.dz.loaded .dz-loaded{{display:block;}}
input[type=file]{{display:none;}}

/* ── Status bar ── */
.status{{margin:12px 28px 0;padding:8px 14px;background:#fff;border-radius:8px;
         border-left:4px solid var(--blue);font-size:12px;display:flex;align-items:center;gap:10px;}}
.dot{{width:9px;height:9px;border-radius:50%;background:var(--border);flex-shrink:0;}}
.dot.green{{background:var(--green);}} .dot.amber{{background:var(--amber);}} .dot.red{{background:var(--red);}}

/* ── KPI grid ── */
.kpi-grid{{display:grid;grid-template-columns:repeat(5,1fr);gap:12px;padding:16px 28px 0;}}
.kpi{{background:#fff;border-radius:10px;padding:14px 16px;border-top:4px solid var(--blue);
      box-shadow:var(--shadow);}}
.kpi.r{{border-top-color:var(--red);}}   .kpi.a{{border-top-color:var(--amber);}}
.kpi.g{{border-top-color:var(--green);}}
.kpi.c{{border-top-color:#8B0000;background:#FFF1F1;}}
.kpi-lbl{{font-size:10px;text-transform:uppercase;letter-spacing:.8px;color:var(--muted);font-weight:700;}}
.kpi-val{{font-size:26px;font-weight:800;color:var(--blue);margin:3px 0 1px;line-height:1;}}
.kpi.r .kpi-val{{color:var(--red);}} .kpi.a .kpi-val{{color:#7D5A00;}} .kpi.g .kpi-val{{color:#375623;}}
.kpi.c .kpi-val{{color:#8B0000;}}
.kpi-sub{{font-size:10px;color:#bbb;}}

/* ── Section layout ── */
.sec{{padding:16px 28px 0;}}
.two-col{{display:grid;grid-template-columns:1fr 1fr;gap:14px;}}
.three-col{{display:grid;grid-template-columns:1fr 1fr 1fr;gap:14px;}}
.panel{{background:#fff;border-radius:10px;box-shadow:var(--shadow);overflow:hidden;}}
.panel-hdr{{background:var(--blue);color:#fff;padding:9px 14px;font-size:13px;font-weight:700;
            display:flex;align-items:center;justify-content:space-between;}}
.panel-hdr span{{font-size:11px;font-weight:400;opacity:.75;}}
.panel-body{{padding:12px 14px;}}

/* ── Tables ── */
.tbl-wrap{{overflow:auto;max-height:380px;}}
table{{width:100%;border-collapse:collapse;font-size:12px;}}
thead th{{background:var(--dark);color:#fff;padding:8px 10px;text-align:left;
          font-weight:700;position:sticky;top:0;cursor:pointer;user-select:none;white-space:nowrap;}}
thead th:hover{{background:var(--dark2);}}
tbody td{{padding:7px 10px;border-bottom:1px solid #F0F0F0;white-space:nowrap;}}
tbody tr:last-child td{{border-bottom:none;}}
tbody tr:hover{{background:#fafafa;}}
.row-r{{background:#FFF5F5!important;}} .row-a{{background:#FFFBF0!important;}}
.num{{text-align:right;font-variant-numeric:tabular-nums;}}
.badge{{display:inline-block;padding:1px 7px;border-radius:12px;font-size:10px;font-weight:800;}}
.b-r{{background:var(--rbg);color:var(--red);}}
.b-a{{background:var(--abg);color:#7D5A00;}}
.b-g{{background:var(--gbg);color:#375623;}}
.b-b{{background:var(--bpale);color:var(--blue);}}
.tag{{display:inline-block;margin:1px 2px;padding:2px 6px;background:var(--bpale);
      color:var(--blue);border-radius:10px;font-size:10px;white-space:nowrap;}}
.tag.r{{background:var(--rbg);color:var(--red);}}
.tag.a{{background:var(--abg);color:#7D5A00;}}

/* ── Bar charts ── */
.bars{{list-style:none;display:grid;gap:9px;}}
.bar-row{{display:flex;align-items:center;gap:8px;font-size:12px;}}
.bar-label{{min-width:130px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}}
.bar-track{{flex:1;height:8px;background:#E2E2E2;border-radius:4px;overflow:hidden;}}
.bar-fill{{height:100%;border-radius:4px;background:linear-gradient(90deg,#FE5E00,#FF8C40);}}
.bar-fill.r{{background:linear-gradient(90deg,var(--red),#E05555);}}
.bar-fill.a{{background:linear-gradient(90deg,var(--amber),#FFD966);}}
.bar-fill.g{{background:linear-gradient(90deg,var(--green),#92D050);}}
.bar-fill.o{{background:linear-gradient(90deg,#FE5E00,#FF8C40);}}
.bar-count{{min-width:38px;text-align:right;font-size:11px;color:var(--muted);font-variant-numeric:tabular-nums;}}

/* ── Full-width table section ── */
.full-tbl-hdr{{display:flex;align-items:center;justify-content:space-between;margin-bottom:8px;}}
.tbl-title{{font-size:14px;font-weight:700;color:var(--blue);}}
.controls{{display:flex;gap:8px;align-items:center;}}
.search{{padding:6px 11px;border:1px solid var(--border);border-radius:6px;font-size:12px;width:200px;outline:none;}}
.search:focus{{border-color:var(--blue2);}}
.btn{{padding:8px 13px;min-height:40px;border-radius:6px;border:none;cursor:pointer;font-size:11px;font-weight:700;
      transition-property:transform,background-color,opacity;transition-duration:.15s;}}
.btn:active:not(:disabled){{transform:scale(.96);}}
.btn-b{{background:var(--blue);color:#fff;}} .btn-b:hover{{background:var(--blue2);}}
.btn-o{{background:#fff;border:1px solid var(--blue);color:var(--blue);}}
.btn-o:hover{{background:var(--bpale);}}
.btn-x{{background:rgba(255,255,255,.18);border:1px solid rgba(255,255,255,.55);color:#fff;
        padding:6px 9px;min-height:40px;font-size:10px;margin-left:8px;flex-shrink:0;white-space:nowrap;}}
.btn-x:hover{{background:rgba(255,255,255,.32);}}
.btn:disabled{{opacity:.4;cursor:default;}}

/* ── Progress panels ── */
.prog-head{{margin-bottom:12px;}}
.prog-pct{{font-size:26px;font-weight:800;color:var(--dark);line-height:1;}}
.prog-pct span{{font-size:12px;font-weight:600;color:var(--muted);margin-left:5px;}}
.prog-track{{height:9px;background:var(--soft);border-radius:6px;overflow:hidden;margin:7px 0 4px;}}
.prog-done{{height:100%;background:var(--green);border-radius:6px;transition:width .4s;}}
.prog-cap{{font-size:11px;color:var(--muted);}}
.pstat-grid{{display:grid;grid-template-columns:repeat(5,1fr);gap:8px;}}
.pstat{{background:var(--soft);border-radius:8px;padding:9px 6px;text-align:center;border-top:3px solid var(--border);}}
.pstat.g{{border-top-color:var(--green);}} .pstat.a{{border-top-color:var(--amber);}} .pstat.r{{border-top-color:var(--red);}}
.pstat-val{{font-size:18px;font-weight:800;color:var(--dark);}}
.pstat-lbl{{font-size:10px;color:var(--muted);margin-top:2px;}}

/* ── Mini workload bars ── */
.mini{{display:inline-block;width:70px;height:7px;background:#E2E2E2;border-radius:4px;overflow:hidden;vertical-align:middle;}}
.mini-fill{{height:100%;border-radius:4px;background:linear-gradient(90deg,#FE5E00,#FF8C40);}}

/* ── Overlay ── */
.overlay{{display:none;position:fixed;inset:0;background:rgba(44,44,44,.90);z-index:999;
          flex-direction:column;align-items:center;justify-content:center;color:#fff;}}
.overlay.on{{display:flex;}}
.spinner{{width:48px;height:48px;border:4px solid rgba(255,255,255,.25);border-top-color:#fff;
          border-radius:50%;animation:spin .75s linear infinite;margin-bottom:16px;}}
@keyframes spin{{to{{transform:rotate(360deg);}}}}
.ov-title{{font-size:17px;font-weight:700;}}
.ov-sub{{font-size:12px;opacity:.7;margin-top:5px;}}
.prog-wrap{{width:260px;height:5px;background:rgba(255,255,255,.2);border-radius:3px;margin-top:14px;overflow:hidden;}}
.prog-bar{{height:100%;width:0;background:#fff;border-radius:3px;transition:width .3s;}}

/* ── Empty state ── */
.empty{{text-align:center;padding:40px 20px;color:#ccc;}}
.empty-icon{{font-size:36px;margin-bottom:8px;}}
.empty-txt{{font-size:14px;font-weight:700;}}
.empty-sub{{font-size:11px;margin-top:3px;}}

/* ── Footer ── */
.footer{{text-align:center;padding:16px;font-size:10px;color:#bbb;margin-top:16px;}}

@media(max-width:1100px){{
  .kpi-grid{{grid-template-columns:repeat(4,1fr);}}
  .two-col,.three-col{{grid-template-columns:1fr;}}
}}
@media(max-width:750px){{
  .kpi-grid{{grid-template-columns:repeat(2,1fr);}}
  .upload-row{{grid-template-columns:1fr;}}
}}
{team_css}
</style>
</head>
<body>

<!-- Overlay -->
<div class="overlay" id="overlay">
  <div class="spinner"></div>
  <div class="ov-title" id="ov-title">Processing…</div>
  <div class="ov-sub" id="ov-sub">Reading file</div>
  <div class="prog-wrap"><div class="prog-bar" id="prog-bar"></div></div>
</div>

<!-- Header -->
<div class="hdr">
  <div class="hdr-brand">
    <div>{logo_svg}</div>
    <div class="hdr-text">
      <h1>Billing Operations Control Centre</h1>
      <p>Stratum Benefits &nbsp;·&nbsp; Billing Operations Control Centre</p>
    </div>
  </div>
  <div class="hdr-badge" id="lastLoaded">No files loaded</div>
</div>

<!-- Upload zones -->
<div class="upload-row">
  <div class="dz" id="dz-tracker" onclick="document.getElementById('fi-tracker').click()">
    <div class="dz-icon">📋</div>
    <div class="dz-title">Billing Tracker</div>
    <div class="dz-sub">Drop .xlsx here · click to browse</div>
    <div class="dz-loaded" id="lbl-tracker">✓ Loaded</div>
  </div>
  <div class="dz" id="dz-owls" onclick="document.getElementById('fi-owls').click()">
    <div class="dz-icon">📂</div>
    <div class="dz-title">OWLS Daily Report</div>
    <div class="dz-sub">Drop .xlsx or .csv here · click to browse</div>
    <div class="dz-loaded" id="lbl-owls">✓ Loaded</div>
  </div>
</div>
<input type="file" id="fi-tracker" accept=".xlsx,.xls">
<input type="file" id="fi-owls"    accept=".xlsx,.csv,.xls">

<!-- Status -->
<div class="status-warn" id="period-warn" style="display:none;margin:8px 28px 0;padding:8px 14px;background:#FFF2CC;border-left:4px solid var(--amber);border-radius:8px;font-size:12px;color:#7D5A00"></div>
<div class="status">
  <div class="dot" id="dot"></div>
  <span id="statusTxt">Ready — upload the Billing Tracker and/or OWLS daily report to begin</span>
  <label style="font-size:11px;color:var(--muted);white-space:nowrap">Tracker month
    <input type="month" id="tracker-month" onchange="setTrackerMonth(this.value)" disabled
      style="font-size:11px;padding:3px 5px;border:1px solid var(--border);border-radius:5px"></label>
  <button class="btn btn-o" id="export-all" onclick="exportAllReports()" style="margin-left:auto" disabled>⬇ Export all reports (.xlsx)</button>
</div>

<!-- KPI grid -->
<div class="kpi-grid">
  <div class="kpi">  <div class="kpi-lbl">Total Groups</div>     <div class="kpi-val" id="k-groups">—</div><div class="kpi-sub">tracked</div></div>
  <div class="kpi r"><div class="kpi-lbl">Provisional Overdue</div><div class="kpi-val" id="k-prov">—</div>  <div class="kpi-sub">not sent · prov date (col E) passed</div></div>
  <div class="kpi c"><div class="kpi-lbl">Critical Provisionals</div><div class="kpi-val" id="k-critical">—</div><div class="kpi-sub">provisional and final dates passed</div></div>
  <div class="kpi g"><div class="kpi-lbl">Provisionals Released</div><div class="kpi-val" id="k-provsent">—</div><div class="kpi-sub">released or completed manually</div></div>
  <div class="kpi a"><div class="kpi-lbl">Provisional Manual</div> <div class="kpi-val" id="k-manual">—</div><div class="kpi-sub">manual provisional billing</div></div>
  <div class="kpi a"><div class="kpi-lbl">OWLS Issues</div>      <div class="kpi-val" id="k-owls">—</div>  <div class="kpi-sub">OWLS mentioned (system issues)</div></div>
  <div class="kpi r"><div class="kpi-lbl">Final Overdue</div>    <div class="kpi-val" id="k-final">—</div> <div class="kpi-sub">not sent · final date (col G) passed</div></div>
  <div class="kpi g"><div class="kpi-lbl">Finals Released</div>  <div class="kpi-val" id="k-finsent">—</div><div class="kpi-sub">released or completed manually</div></div>
  <div class="kpi r"><div class="kpi-lbl">High-Risk Bal</div>    <div class="kpi-val" id="k-high">—</div>  <div class="kpi-sub">owing or in credit &ge; 50% of premium</div></div>
  <div class="kpi">  <div class="kpi-lbl">Net Outstanding</div>  <div class="kpi-val" id="k-netout">—</div><div class="kpi-sub">all matched groups</div></div>
</div>

{team_changes_html}

<!-- Row 1: Workload + Immediate Actions -->
<div class="sec">
  <div class="two-col">
    <div class="panel">
      <div class="panel-hdr">Workload by Billing Specialist <span id="spec-sub"></span></div>
      <div class="tbl-wrap" id="spec-tbl">
        <div class="empty"><div class="empty-icon">👤</div><div class="empty-txt">Upload Billing Tracker</div></div>
      </div>
    </div>
    <div class="panel">
      <div class="panel-hdr">Immediate Action List <span>high balance &amp; multi-flag accounts</span>
        <button class="btn btn-x" onclick="exportActions()">⬇ Excel</button></div>
      <div class="tbl-wrap" id="action-tbl">
        <div class="empty"><div class="empty-icon">🚨</div><div class="empty-txt">Upload both files for action list</div></div>
      </div>
    </div>
  </div>
</div>

<!-- Row 2: Mix charts -->
<div class="sec">
  <div class="three-col">
    <div class="panel">
      <div class="panel-hdr">Provisional Status Mix</div>
      <div class="panel-body" id="mix-status">
        <div class="empty"><div class="empty-icon">📊</div><div class="empty-txt">Upload Billing Tracker</div></div>
      </div>
    </div>
    <div class="panel">
      <div class="panel-hdr">Payment Method Mix</div>
      <div class="panel-body" id="mix-payment">
        <div class="empty"><div class="empty-icon">💳</div><div class="empty-txt">Upload Billing Tracker</div></div>
      </div>
    </div>
    <div class="panel">
      <div class="panel-hdr">Exception Mix</div>
      <div class="panel-body" id="mix-exception">
        <div class="empty"><div class="empty-icon">⚠️</div><div class="empty-txt">Upload Billing Tracker</div></div>
      </div>
    </div>
  </div>
</div>

<!-- Row 2b: Provisional vs Final progress summary -->
<div class="sec">
  <div class="two-col">
    <div class="panel">
      <div class="panel-hdr">Provisional Billings — Progress <span>per "Provisional Billings" sheet · col E</span></div>
      <div class="panel-body" id="prov-progress">
        <div class="empty"><div class="empty-icon">📤</div><div class="empty-txt">Upload Billing Tracker</div></div>
      </div>
    </div>
    <div class="panel">
      <div class="panel-hdr">Final Invoices — Progress <span>per "Final Billings Tracker" sheet · col G</span></div>
      <div class="panel-body" id="final-progress">
        <div class="empty"><div class="empty-icon">🧾</div><div class="empty-txt">Upload Billing Tracker</div></div>
      </div>
    </div>
  </div>
</div>

<!-- Row 3: Critical provisionals -->
<div class="sec">
  <div class="panel">
    <div class="panel-hdr" style="background:#8B0000">Critical Provisionals <span id="critical-sub"></span>
      <button class="btn btn-x" onclick="exportCriticalProvisionals()">⬇ Excel</button></div>
    <div class="tbl-wrap" id="critical-tbl" style="max-height:300px;">
      <div class="empty"><div class="empty-icon">!</div><div class="empty-txt">Upload Billing Tracker</div></div>
    </div>
  </div>
</div>

<!-- Row 4: Overdue items (Provisional + Final) -->
<div class="sec">
  <div class="two-col">
    <div class="panel">
      <div class="panel-hdr">Provisional Overdue <span id="overdue-sub"></span>
        <button class="btn btn-x" onclick="exportProvOverdue()">⬇ Excel</button></div>
      <div class="tbl-wrap" id="overdue-tbl">
        <div class="empty"><div class="empty-icon">⏰</div><div class="empty-txt">Upload Billing Tracker</div></div>
      </div>
    </div>
    <div class="panel">
      <div class="panel-hdr">Final Overdue <span id="notstarted-sub"></span>
        <button class="btn btn-x" onclick="exportFinalOverdue()">⬇ Excel</button></div>
      <div class="tbl-wrap" id="notstarted-tbl">
        <div class="empty"><div class="empty-icon">📭</div><div class="empty-txt">Upload Billing Tracker</div></div>
      </div>
    </div>
  </div>
</div>

<!-- Row 5: OWLS-only groups -->
<div class="sec">
  <div class="panel">
    <div class="panel-hdr">Groups in OWLS not on Billing Tracker <span id="owls-only-sub"></span>
      <button class="btn btn-x" onclick="exportOwlsOnly()">⬇ Excel</button></div>
    <div class="tbl-wrap" id="owls-only-tbl" style="max-height:280px;">
      <div class="empty"><div class="empty-icon">🔗</div><div class="empty-txt">Upload both files to see unmatched OWLS groups</div></div>
    </div>
  </div>
</div>

<!-- Row 6: Full Group Balance Summary -->
<div class="sec">
  <div class="full-tbl-hdr">
    <div class="tbl-title">Group Balance Summary (OWLS)</div>
    <div class="controls">
      <input class="search" id="gbs-search" placeholder="🔍 Search group…" oninput="filterGBS()" disabled>
      <button class="btn btn-o" id="gbs-export" onclick="exportGBS()" disabled>⬇ Export Excel</button>
    </div>
  </div>
  <div class="panel">
    <div class="tbl-wrap" id="gbs-tbl">
      <div class="empty"><div class="empty-icon">📋</div><div class="empty-txt">Upload OWLS Report</div><div class="empty-sub">Group balance data will appear here</div></div>
    </div>
  </div>
</div>

<!-- Row 7: Live-only Group Balance Summary -->
<div class="sec" style="padding-bottom:28px;">
  <div class="full-tbl-hdr">
    <div class="tbl-title">Group Balance Summary (Live Policies Only)</div>
    <div class="controls">
      <input class="search" id="gbs-live-search" placeholder="Search group..." oninput="filterGBSLive()" disabled>
      <button class="btn btn-o" id="gbs-live-export" onclick="exportGBSLive()" disabled>⬇ Export Excel</button>
    </div>
  </div>
  <div class="panel">
    <div class="tbl-wrap" id="gbs-live-tbl">
      <div class="empty"><div class="empty-icon">📋</div><div class="empty-txt">Upload OWLS Report</div><div class="empty-sub">Live-policy balances will appear here</div></div>
    </div>
  </div>
</div>

{team_html}

<div class="footer">Stratum Benefits &nbsp;·&nbsp; Billing Operations Control Centre (December 2026) &nbsp;·&nbsp; Provisional billings (col E) &amp; final invoices (col G) tracked separately &nbsp;·&nbsp; Balance risk is % of premium</div>

<script>
// ══════════════════════════════════════════════════════════════════
//  Constants & state
// ══════════════════════════════════════════════════════════════════
const HIGH   = 50000;
const TODAY  = new Date(); TODAY.setHours(0,0,0,0);
const PRODUCTS = ['Dental Assure','Funeral','Gap Access','Gap Cover','History','Primary Health'];

const ST = {{
  tracker:  null,   // Map<grpId, TrackerRow>
  owls:     null,   // Map<grpId, OWLSRow>
  joined:   null,   // Array<JoinedRow>
  owlsOnly: [],     // OWLS groups not in tracker (FIX 7)
  gbsData:  [],     // for Group Balance Summary sort/filter
  gbsLiveData: [],  // live-policy premium/outstanding variation
  gbsSortCol: 8, gbsSortAsc: false,
  period: {{ month: TODAY.getMonth(), year: TODAY.getFullYear() }},  // tracker month/year
}};

// ══════════════════════════════════════════════════════════════════
//  Drag & drop wiring
// ══════════════════════════════════════════════════════════════════
wireDZ('dz-tracker','fi-tracker',f=>loadTracker(f));
wireDZ('dz-owls',   'fi-owls',   f=>loadOWLS(f));

function wireDZ(dzId, fiId, handler) {{
  const dz = document.getElementById(dzId);
  const fi = document.getElementById(fiId);
  dz.addEventListener('dragover', e=>{{e.preventDefault();dz.classList.add('over');}});
  dz.addEventListener('dragleave',()=>dz.classList.remove('over'));
  dz.addEventListener('drop',e=>{{
    e.preventDefault(); dz.classList.remove('over');
    if(e.dataTransfer.files[0]) handler(e.dataTransfer.files[0]);
  }});
  fi.addEventListener('change',()=>{{if(fi.files[0]) handler(fi.files[0]);}});
}}

// ══════════════════════════════════════════════════════════════════
//  Load Billing Tracker
// ══════════════════════════════════════════════════════════════════
function loadTracker(file) {{
  showOv('Reading Billing Tracker…',10);
  const reader = new FileReader();
  reader.onload = e => {{
    setTimeout(()=>{{
      try {{
        updateOv('Parsing sheets…',30);
        const wb = XLSX.read(e.target.result,{{type:'array',cellDates:true}});
        updateOv('Building group index…',60);
        ST.tracker = parseTracker(wb, file.name);
        markDZ('dz-tracker','lbl-tracker',file.name);
        updateOv('Rendering…',85);
        setTimeout(()=>{{joinAndRender(); hideOv();}},40);
      }} catch(err) {{hideOv(); alert('Tracker error: '+err.message); console.error(err);}}
    }},60);
  }};
  reader.readAsArrayBuffer(file);
}}

// ══════════════════════════════════════════════════════════════════
//  Load OWLS
// ══════════════════════════════════════════════════════════════════
function loadOWLS(file) {{
  const isCSV = file.name.toLowerCase().endsWith('.csv');
  showOv('Reading OWLS Report…',10);
  const reader = new FileReader();
  reader.onload = e => {{
    setTimeout(()=>{{
      try {{
        updateOv('Aggregating groups…',40);
        ST.owls = isCSV ? parseOWLScsv(e.target.result) : parseOWLSxlsx(e.target.result);
        markDZ('dz-owls','lbl-owls',file.name);
        updateOv('Rendering…',85);
        setTimeout(()=>{{joinAndRender(); hideOv();}},40);
      }} catch(err) {{hideOv(); alert('OWLS error: '+err.message); console.error(err);}}
    }},60);
  }};
  if(isCSV) reader.readAsText(file,'UTF-8');
  else       reader.readAsArrayBuffer(file);
}}

// ══════════════════════════════════════════════════════════════════
//  Parse Billing Tracker (multi-sheet)
// ══════════════════════════════════════════════════════════════════
const MONTHS = ['january','february','march','april','may','june','july','august',
               'september','october','november','december'];

// Derive the tracker month/year from the uploaded filename e.g. "Billing Tracker - June 2026.xlsx"
function setTrackerMonth(v) {{
  if(!v || !ST.trackerWb) return;
  const [y,m]=v.split('-').map(Number);
  ST.tracker = parseTracker(ST.trackerWb, ST.trackerName, {{month:m-1, year:y, fromName:true, manual:true}});
  joinAndRender();
}}

function showPeriodWarning() {{
  const el=document.getElementById('period-warn'), inp=document.getElementById('tracker-month');
  const p=ST.period; if(!ST.tracker||!p) {{ el.style.display='none'; return; }}
  inp.disabled=false; inp.value=p.year+'-'+String(p.month+1).padStart(2,'0');
  const label=MONTHS[p.month].replace(/^./,c=>c.toUpperCase())+' '+p.year;
  const msgs=[];
  if(!p.fromName) msgs.push('The tracker file name has no month and year, so '+label+' was assumed. Pick the correct month on the right if this is wrong.');
  const monthsBehind=(TODAY.getFullYear()-p.year)*12+(TODAY.getMonth()-p.month);
  if(monthsBehind>=1 && !p.manual) msgs.push('This tracker is for '+label+', which is in the past. Every unreleased billing will show as overdue. Upload the current tracker or pick the month.');
  el.innerHTML=msgs.map(esc).join('<br>'); el.style.display=msgs.length?'block':'none';
}}

function trackerPeriod(fileName) {{
  const s = (fileName||'').toLowerCase();
  let mo = -1, yr = -1;
  for (let i=0;i<12;i++) {{ if (s.includes(MONTHS[i])) {{ mo=i; break; }} }}
  const ym = s.match(/(20\\d{{2}})/); if (ym) yr = parseInt(ym[1]);
  const fromName = mo>=0 && yr>=0;
  if (mo<0) mo = TODAY.getMonth();
  if (yr<0) yr = TODAY.getFullYear();
  return {{ month:mo, year:yr, fromName }};
}}

// ══════════════════════════════════════════════════════════════════
//  Release rules (agreed definitions, Dec 2026)
//  Released : the billing / final invoice was sent out. Evidence = Billing Released
//             column shows the checking-file text ("Template Report Checking (...): date"),
//             a date, "Yes", or the word "released" (not "not released").
//  Manual   : released by the billings specialist instead of the system. Evidence = "manual"
//             together with sent/released ("Manual Released", "Manual sent", "Manual billing
//             released"). Counts as released. "Will send manual" does NOT count.
//  OWLS     : the word "OWLS" in Billing Released, Notes or the Manual/OWLS reason column.
//             A system-issue tag; it does not by itself mark the billing as sent.
//  Anything else in Billing Released (e.g. "No", "Billing not pulling members") = not released.
// ══════════════════════════════════════════════════════════════════
const RX_MANUAL_SENT = /\\bmanual(ly)?\\s*(billing\\s*|invoice\\s*|provisional\\s*|final\\s*)?(sent|released|send out done)\\b|\\b(sent|released)\\s*(out\\s*)?manual(ly)?\\b|^\\s*manual\\s*$/i;
const RX_SYSTEM_RELEASE = /template report checking|^\\s*yes\\b|^\\s*\\d{{4}}[\\/\\-]\\d{{1,2}}[\\/\\-]\\d{{1,2}}|^\\s*\\d{{1,2}}[\\/\\-]\\d{{1,2}}[\\/\\-]\\d{{4}}|gmt[+\\-]\\d{{4}}|^\\s*went with\\b/i;
const RX_RELEASED_WORD = /\\breleased\\b/i;
const RX_NOT_RELEASED = /\\bnot\\s+(yet\\s+)?released\\b|\\bready to release\\b/i;
const RX_OWLS = /\\bowls\\b/i;
const RX_ANNUAL = /\\bannual\\s+billing/i;

function classifyRelease(releaseCell, notesRaw, reason) {{
  const isDate = releaseCell instanceof Date && !isNaN(releaseCell);
  const rel = isDate ? releaseCell.toISOString().slice(0,10) : str(releaseCell);
  const notes = str(notesRaw), why = str(reason);
  const short = t => t.length>60 ? t.slice(0,57)+'…' : t;
  const owls = RX_OWLS.test(rel) || RX_OWLS.test(notes) || RX_OWLS.test(why);
  let manual=false, released=false, rule='';
  for (const [src,txt] of [['Billing Released',rel],['Notes',notes],['Manual / OWLS reason',why]]) {{
    if (txt && RX_MANUAL_SENT.test(txt)) {{ manual=true; rule=`Manual release: ${{src}} says "${{short(txt)}}"`; break; }}
  }}
  if (!manual) {{
    if (isDate || RX_SYSTEM_RELEASE.test(rel)) {{ released=true; rule=`Released: Billing Released shows "${{short(rel)}}"`; }}
    else if (RX_RELEASED_WORD.test(rel) && !RX_NOT_RELEASED.test(rel)) {{ released=true; rule=`Released: Billing Released says "${{short(rel)}}"`; }}
    else if (RX_RELEASED_WORD.test(notes) && !RX_NOT_RELEASED.test(notes)) {{ released=true; rule=`Released: Notes say "${{short(notes)}}"`; }}
  }}
  const sent = manual || released;
  let status;
  if (manual) status='Manual';
  else if (released) status='Released';
  else if (RX_ANNUAL.test(rel) || RX_ANNUAL.test(notes) || RX_ANNUAL.test(why)) {{
    // Annual billings are released in December through a separate process outside the tracker.
    status='Annual'; rule='Not due: annual billing (released in December, separate process)';
  }}
  else if (rel && !/^\\s*no\\b/i.test(rel)) {{ status='Check'; rule=`Not counted as released: Billing Released text not recognised ("${{short(rel)}}")`; }}
  else {{
    const combined=[notes,why].filter(Boolean).join(' | ');
    status = (combined && combined.toLowerCase()!=='none') ? 'In Progress' : 'Not Sent';
    rule = rel ? `Not released: Billing Released says "${{short(rel)}}"` : 'Not released: Billing Released is blank';
  }}
  if (owls) rule += ' · OWLS issue noted';
  const notDue = status==='Annual';
  return {{ released, manual, owls, sent, notDue, status, rule, release: rel }};
}}

// "07th" / "01st" / "15th"  ->  7 / 1 / 15
function dayNum(v) {{
  if (v===null||v===undefined) return null;
  if (v instanceof Date) return isNaN(v) ? null : v.getDate();
  const t = String(v).trim();
  const full = t.match(/^\\d{{4}}[\\/\\-]\\d{{1,2}}[\\/\\-](\\d{{1,2}})/);   // 2026/03/05 -> 5, never "20"
  if (full) return parseInt(full[1]);
  const m = t.match(/^(\\d{{1,2}})(?!\\d)/);
  return m ? parseInt(m[1]) : null;
}}

// Build a due date from a day-of-month within the tracker period.
// RULE (Natascha): FINAL invoices scheduled for the 1st are due the 1st of the FOLLOWING month.
function dueDateFor(day, isFinal) {{
  if (!day) return null;
  let mo = ST.period.month, yr = ST.period.year;
  if (isFinal && day===1) {{ mo+=1; if (mo>11) {{ mo=0; yr++; }} }}
  return new Date(yr, mo, day);
}}

// Column resolver: header-name match (exact then startsWith) with positional fallback
function colResolver(hdr) {{
  return (names, fallback) => {{
    for (const name of names) {{
      const exact = hdr.indexOf(name); if (exact>=0) return exact;
      const partial = hdr.findIndex(h => name.length>6 &&
                       h.startsWith(name.slice(0, Math.min(18,name.length))));
      if (partial>=0) return partial;
    }}
    return fallback;
  }};
}}

function findSheet(wb, candidates) {{
  for (const want of candidates) {{
    const f = wb.SheetNames.find(n => n.toLowerCase().trim()===want);
    if (f) return f;
  }}
  return null;
}}

// Read one tracker sheet into Map<id, streamInfo>.  isFinal switches col E (provisional)
// vs col G (final) for the due-day, and applies the 1st-of-next-month rule for finals.
function readSheetStream(wb, sheetName, isFinal) {{
  const map = new Map();
  const raw = XLSX.utils.sheet_to_json(wb.Sheets[sheetName],{{header:1,defval:''}});
  if (!raw || raw.length<2) return map;
  const hdr = raw[0].map(c=>String(c).toLowerCase().trim());
  const R = colResolver(hdr);
  const COL = {{
    id     : R(['policygroup_policygroupid'], 0),
    name   : R(['policygroup_policygroupname'], 1),
    spec   : R(['policygroup_internalaccountmanager','billings specialist'], 3),
    pay    : R(['policygroup_paymentmethod'], 9),
    provDay: R(['provisional billing date','policygroup_proformainvoicedate'], 4),
    finDay : R(['final invoice date','policygroup_finalinvoicedate'], 6),
    release: R(['billing released (dates only)','billing released'], 11),
    notes  : R(['notes (manual','notes'], 12),
    reason : R(['manual / owls reason'], 13),
  }};
  for (let r=1; r<raw.length; r++) {{
    const row = raw[r];
    const id  = str(row[COL.id]);
    if (!id || id==='policygroup_policygroupid') continue;
    if (map.has(id)) continue; // first-occurrence wins
    const notesRaw = str(row[COL.notes]);
    const reason   = str(row[COL.reason]);
    const combined = [notesRaw,reason].filter(Boolean).join(' | ');
    const dueDay   = isFinal ? dayNum(row[COL.finDay]) : dayNum(row[COL.provDay]);
    const dueDate  = dueDateFor(dueDay, isFinal);
    const c        = classifyRelease(row[COL.release], notesRaw, reason);
    const {{released, manual, owls, sent, notDue, status, rule, release}} = c;
    const overdue  = !sent && !notDue && dueDate && dueDate < TODAY;
    map.set(id, {{
      id, name:str(row[COL.name]), spec:str(row[COL.spec]), pay:str(row[COL.pay]),
      dueDay, dueDate, released, manual, owls, sent, notDue, overdue, status, rule,
      release, notes: combined,
    }});
  }}
  return map;
}}

// Parse the workbook into Map<id, group> with SEPARATE provisional + final streams.
function parseTracker(wb, fileName, periodOverride) {{
  ST.period = periodOverride || trackerPeriod(fileName);
  ST.trackerWb = wb; ST.trackerName = fileName;

  const managerById = new Map(), managerByName = new Map();
  for (const sheetName of wb.SheetNames) {{
    const raw = XLSX.utils.sheet_to_json(wb.Sheets[sheetName],{{header:1,defval:''}});
    if (!raw.length) continue;
    const hdr = raw[0].map(c=>String(c).toLowerCase().trim());
    const R = colResolver(hdr);
    const idCol = R(['policygroup_policygroupid'],0);
    const nameCol = R(['policygroup_policygroupname'],1);
    const managerCol = R(['policygroup_internalaccountmanager'],3);
    for (let i=1;i<raw.length;i++) {{
      const id=str(raw[i][idCol]), name=str(raw[i][nameCol]), manager=str(raw[i][managerCol]);
      if (manager && id && !managerById.has(id)) managerById.set(id,manager);
      if (manager && name && !managerByName.has(name.toLowerCase())) managerByName.set(name.toLowerCase(),manager);
    }}
  }}

  const provSheet = findSheet(wb, ['provisional billings']);
  const provMap   = provSheet ? readSheetStream(wb, provSheet, false) : new Map();

  // Finals: prefer the combined "Final Billings Tracker" sheet; else merge legacy batch sheets
  const finSheet = findSheet(wb, ['final billings tracker']);
  let finMap;
  if (finSheet) {{
    finMap = readSheetStream(wb, finSheet, true);
  }} else {{
    finMap = new Map();
    for (const n of wb.SheetNames) {{
      if (n.toLowerCase().includes('batch')) {{
        const m = readSheetStream(wb, n, true);
        for (const [k,v] of m) if (!finMap.has(k)) finMap.set(k,v);
      }}
    }}
  }}

  // Combined dict over the union of group ids
  const dict = new Map();
  const ids  = new Set([...provMap.keys(), ...finMap.keys()]);
  for (const id of ids) {{
    const p = provMap.get(id) || null;
    const f = finMap.get(id)  || null;
    const base = p || f;
    dict.set(id, {{
      id,
      name       : base.name,
      specialist : base.spec,
      accountManager: base.spec || managerById.get(id) || managerByName.get(base.name.toLowerCase()) || '',
      payMethod  : base.pay,
      prov       : p,
      final      : f,
      // convenience aggregates for KPIs / sections
      provOverdue : !!(p && p.overdue),
      finalOverdue: !!(f && f.overdue),
      provManual  : !!(p && p.manual),
      provSent    : !!(p && p.sent),
      finalSent   : !!(f && f.sent),
      criticalProvisional: !!(p && f && !p.sent && !p.notDue && p.dueDate && f.dueDate && p.dueDate < TODAY && f.dueDate < TODAY),
      isManual    : !!((p&&p.manual) || (f&&f.manual)),
      hasOwls     : !!((p&&p.owls)   || (f&&f.owls)),
      provStatus  : p ? p.status : '—',
      provRule    : p ? p.rule : '',
      finalRule   : f ? f.rule : '',
      finalStatus : f ? f.status : '—',
      status      : p ? p.status : (f ? f.status : '—'),   // overall ≈ provisional progress
      notes       : (p ? p.notes : '') || (f ? f.notes : ''),
    }});
  }}
  dict.managerById = managerById;
  dict.managerByName = managerByName;
  return dict;
}}

// ══════════════════════════════════════════════════════════════════
//  Parse OWLS Excel
// ══════════════════════════════════════════════════════════════════
function parseOWLSxlsx(ab) {{
  const wb  = XLSX.read(ab,{{type:'array',cellDates:false,dense:true,cellStyles:false,cellNF:false,cellText:false}});
  const ws  = wb.Sheets[wb.SheetNames[0]];
  const raw = XLSX.utils.sheet_to_json(ws,{{header:1,defval:''}});
  return aggregateOWLS(raw);
}}
function parseOWLScsv(text) {{
  const lines = text.split(/\\r?\\n/);
  let hiRow = -1;
  for(let i=0;i<Math.min(15,lines.length);i++) {{
    if(lines[i].toLowerCase().includes('policynumber')){{hiRow=i;break;}}
  }}
  if(hiRow<0) hiRow=7;
  const rows = lines.slice(hiRow).map(splitCSV);
  return aggregateOWLS(rows);
}}
function aggregateOWLS(rows) {{
  const hi  = findHdrRow(rows);
  const hdr = rows[hi].map(c=>String(c).toLowerCase().trim());
  const ci  = name => {{ const i=hdr.indexOf(name); return i>=0?i:null; }};
  const C = {{
    grpId  : ci('policygroupid')      ?? 15,
    grpName: ci('policygroupname')    ?? 16,
    product: ci('productsetupname')   ?? 4,
    prem   : ci('totalpremium')       ?? 11,
    outbal : ci('outstandingbalance') ?? 12,
    cancel : ci('cancellationdate')   ?? 2,
    status : ci('status') ?? ci('policystatus') ?? 9,
  }};
  const dict = new Map();
  for(let r=hi+1;r<rows.length;r++) {{
    const row=rows[r]; if(!row||row.length<3) continue;
    const id   = str(row[C.grpId]);
    const gn   = str(row[C.grpName]);
    if(!id&&!gn) continue;
    const key  = id||gn;
    if(!dict.has(key)) dict.set(key,{{
      id,name:gn,live:0,cancelled:0,pending:0,otherStatuses:{{}},total:0,premium:0,outstanding:0,
      livePremium:0,liveOutstanding:0,
      products:Object.fromEntries(PRODUCTS.map(p=>[p,{{live:0,cancelled:0}}])),
      accountManager:'',notes:''
    }});
    const g = dict.get(key);
    const status = str(row[C.status]).toLowerCase();
    const cd = str(row[C.cancel]);
    const isLive = status==='live' || (!status && (!cd || cd==='null' || cd==='0'));
    const isCancelled = status==='cancelled' || status==='not taken up' || (!status && !!cd && cd!=='null' && cd!=='0');
    const premium = toNum(row[C.prem]), outstanding = toNum(row[C.outbal]);
    g.total++;
    if(isLive) {{
      g.live++; g.livePremium += premium; g.liveOutstanding += outstanding;
    }} else if(isCancelled) g.cancelled++;
    else {{ g.pending++; const k=status||'(blank)'; g.otherStatuses[k]=(g.otherStatuses[k]||0)+1; }}
    g.premium += premium;
    g.outstanding += outstanding;

    const rawProduct = str(row[C.product]);
    const product = PRODUCTS.find(p=>p.toLowerCase()===rawProduct.toLowerCase());
    if(product && isLive) g.products[product].live++;
    if(product && isCancelled) g.products[product].cancelled++;
  }}
  dict.byName = new Map([...dict.values()].filter(g=>g.name).map(g=>[g.name.toLowerCase(),g]));
  return dict;
}}
function findHdrRow(rows) {{
  for(let i=0;i<Math.min(15,rows.length);i++) {{
    for(let j=0;j<rows[i].length;j++) {{
      if(String(rows[i][j]).toLowerCase().trim()==='policynumber') return i;
    }}
  }}
  return 7;
}}

// ══════════════════════════════════════════════════════════════════
//  Join + render everything
// ══════════════════════════════════════════════════════════════════
function joinAndRender() {{
  const tracker = ST.tracker;
  const owls    = ST.owls;

  // Build joined array
  const joined = [];

  if(tracker) {{
    for(const [id, t] of tracker) {{
      const o = owls ? (owls.get(id) || owls.byName?.get((t.name||'').toLowerCase()) || null) : null;
      const row = {{
        ...t,
        outstanding : o ? o.outstanding : 0,
        premium     : o ? o.premium     : 0,
        live        : o ? o.live        : 0,
        cancelled   : o ? o.cancelled   : 0,
        matched     : !!o,
      }};
      row.isHighRisk = riskScore(row) >= 2; // FIX 6: % based
      joined.push(row);
    }}
  }}

  // FIX 7: OWLS-only rows (in OWLS but NOT in tracker)
  ST.owlsOnly = [];
  if(owls) {{
    for(const [key, o] of owls) {{
      const trackerByName = tracker && [...tracker.values()].find(t=>(t.name||'').toLowerCase()===(o.name||'').toLowerCase());
      const trackerRow = tracker && (tracker.get(o.id) || trackerByName);
      const inTracker = !!trackerRow;
      if(!inTracker) {{
        const manager = tracker?.managerById?.get(o.id) || tracker?.managerByName?.get((o.name||'').toLowerCase()) || '';
        const row = {{
          id:o.id||key, name:o.name, specialist:manager||'—', accountManager:manager, payMethod:'', status:'OWLS only',
          prov:null, final:null,
          isManual:false, hasOwls:false, provOverdue:false, finalOverdue:false,
          provManual:false, finalSent:false, provStatus:'—', finalStatus:'—',
          outstanding:o.outstanding, premium:o.premium, live:o.live, cancelled:o.cancelled,total:o.total,pending:o.pending,
          livePremium:o.livePremium, liveOutstanding:o.liveOutstanding, products:o.products,
          matched:false, notes:'',
        }};
        row.isHighRisk = riskScore(row) >= 2;
        joined.push(row);
        ST.owlsOnly.push(row);
      }}
    }}
  }}

  ST.joined = joined;

  // Build OWLS-only list for GBS
  if(owls) {{
    ST.gbsData = [...owls.values()].map(g=>({{
      ...g,
      accountManager: tracker?.get(g.id)?.accountManager ||
        tracker?.managerById?.get(g.id) || tracker?.managerByName?.get((g.name||'').toLowerCase()) || ''
    }}));
    ST.gbsLiveData = ST.gbsData.map(g=>({{...g,premium:g.livePremium,outstanding:g.liveOutstanding}}));
    ST.gbsSortCol=8; ST.gbsSortAsc=false;
    document.getElementById('gbs-search').disabled=false;
    document.getElementById('gbs-export').disabled=false;
    document.getElementById('gbs-live-search').disabled=false;
    document.getElementById('gbs-live-export').disabled=false;
  }}

  renderAll();
}}

// ══════════════════════════════════════════════════════════════════
//  Render all panels
// ══════════════════════════════════════════════════════════════════
function renderAll() {{
  const j = ST.joined || [];
  const t = ST.tracker;
  const o = ST.owls;

  // ── Status bar
  const now = new Date();
  const dot = document.getElementById('dot');
  const hiCnt = j.filter(g=>g.isHighRisk).length;
  dot.className = 'dot' + (hiCnt>0?' red':t?' green':' amber');
  const parts=[];
  if(t) parts.push(fmt(t.size)+' groups from Tracker');
  if(o) parts.push(fmt(o.size)+' groups from OWLS');
  setText('statusTxt', parts.length ? parts.join(' · ')+' · '+now.toLocaleString('en-ZA') : 'Ready');
  setText('lastLoaded', now.toLocaleTimeString('en-ZA'));

  // ── KPIs
  const tArr = t ? [...t.values()] : [];
  const provTotal   = tArr.filter(g=>g.prov).length;
  const provSent    = tArr.filter(g=>g.provSent).length;
  const finalsTotal = tArr.filter(g=>g.final).length;
  const finalsSent  = tArr.filter(g=>g.finalSent).length;
  setText('k-groups',  fmt(tArr.length || (o?o.size:0)));
  setText('k-prov',    fmt(tArr.filter(g=>g.provOverdue).length));
  setText('k-critical',fmt(tArr.filter(g=>g.criticalProvisional).length));
  setText('k-provsent',provTotal ? provSent+' / '+fmt(provTotal) : '—');
  setText('k-manual',  fmt(tArr.filter(g=>g.provManual).length));
  setText('k-owls',    fmt(tArr.filter(g=>g.hasOwls).length));
  setText('k-final',   fmt(tArr.filter(g=>g.finalOverdue).length));
  setText('k-finsent', finalsTotal ? finalsSent+' / '+fmt(finalsTotal) : '—');
  // high-risk = outstanding >= 50% of premium
  setText('k-high',    fmt(j.filter(g=>riskScore(g)>=2).length));
  const totalOut = j.reduce((s,g)=>s+g.outstanding,0);
  setText('k-netout',  currency(totalOut));

  showPeriodWarning();
  if(o) {{
    const other={{}}; for(const g of o.values()) for(const [k,v] of Object.entries(g.otherStatuses||{{}})) other[k]=(other[k]||0)+v;
    const ks=Object.keys(other);
    if(ks.length) setText('statusTxt', document.getElementById('statusTxt').textContent+' · Other OWLS statuses: '+ks.map(k=>k+' '+other[k]).join(', '));
  }}

  // ── Specialist workload
  renderSpecialists(tArr, j);

  // ── Immediate actions
  renderActions(j);

  // ── Mix charts
  renderMix(tArr);

  // ── Provisional vs Final progress summaries
  renderProgress(tArr);

  // ── Overdue tables
  renderOverdue(tArr, j);
  renderCriticalProvisionals(tArr, j);

  // ── Enable export-all once data is loaded
  const expBtn = document.getElementById('export-all');
  if(expBtn) expBtn.disabled = !(t || o);

  // ── OWLS-only groups (FIX 7)
  renderOwlsOnly();

  // ── Group Balance Summary
  renderGBS();
  renderGBSLive();
}}

// ── Specialists ─────────────────────────────────────────────────
function renderSpecialists(tArr, joined) {{
  const box = document.getElementById('spec-tbl');
  if(!tArr.length) {{ box.innerHTML=emptyHtml('👤','Upload Billing Tracker'); return; }}

  const specs = new Map();
  for(const g of tArr) {{
    const s = g.specialist||'(unassigned)';
    if(!specs.has(s)) specs.set(s,{{name:s,total:0,overdue:0,manual:0,owls:0,high:0}});
    const sp = specs.get(s);
    sp.total++;
    if(g.provOverdue||g.finalOverdue) sp.overdue++;
    if(g.isManual) sp.manual++;
    if(g.hasOwls)  sp.owls++;
    // high risk from joined
    const jRow = joined.find(x=>x.id===g.id);
    if(jRow && riskScore(jRow)>=2) sp.high++;
  }}
  const sorted = [...specs.values()].sort((a,b)=>b.total-a.total);
  const maxT   = sorted[0]?.total || 1;

  setText('spec-sub', sorted.length+' specialists');
  box.innerHTML = `<table>
    <thead><tr><th>Specialist</th><th class="num">Accts</th><th class="num">Overdue</th>
    <th class="num">Manual</th><th class="num">OWLS</th><th class="num">High</th><th>Load</th></tr></thead>
    <tbody>
    ${{sorted.map(s=>`<tr>
      <td><strong>${{esc(s.name)}}</strong></td>
      <td class="num">${{fmt(s.total)}}</td>
      <td class="num">${{s.overdue>0?`<span class="badge b-r">${{s.overdue}}</span>`:s.overdue}}</td>
      <td class="num">${{s.manual>0?`<span class="badge b-a">${{s.manual}}</span>`:s.manual}}</td>
      <td class="num">${{s.owls>0?`<span class="badge b-a">${{s.owls}}</span>`:s.owls}}</td>
      <td class="num">${{s.high>0?`<span class="badge b-r">${{s.high}}</span>`:s.high}}</td>
      <td><span class="mini"><span class="mini-fill" style="width:${{Math.round(s.total/maxT*100)}}%"></span></span></td>
    </tr>`).join('')}}
    </tbody></table>`;
}}

// ── Immediate Actions ────────────────────────────────────────────
function renderActions(joined) {{
  const box = document.getElementById('action-tbl');
  if(!joined.length) {{ box.innerHTML=emptyHtml('🚨','Upload both files'); return; }}

  // Flag-score: high-risk=3, manual=2, provOverdue=1, finalOverdue=1, owls=1
  const scored = joined
    .filter(g=>g.isHighRisk||g.provOverdue||g.finalOverdue||(g.isManual&&g.hasOwls))
    .map(g=>{{
      let score=(g.isHighRisk?3:0)+(g.isManual?2:0)+(g.provOverdue?1:0)+(g.finalOverdue?1:0)+(g.hasOwls?1:0);
      return {{...g,score}};
    }})
    .sort((a,b)=>b.outstanding-a.outstanding || b.score-a.score)
    .slice(0,25);

  if(!scored.length) {{ box.innerHTML=emptyHtml('✅','No immediate actions required'); return; }}

  ST.exp_actions = scored;
  box.innerHTML = `<table>
    <thead><tr><th>Group</th><th>Owner</th><th>Status</th><th class="num">Outstanding</th><th>Flags</th></tr></thead>
    <tbody>
    ${{scored.map(g=>{{
      const flags=[];
      if(g.provOverdue)  flags.push('<span class="tag r">Prov overdue</span>');
      if(g.finalOverdue) flags.push('<span class="tag r">Final overdue</span>');
      if(g.isManual)     flags.push('<span class="tag a">Manual</span>');
      if(g.hasOwls)      flags.push('<span class="tag a">OWLS</span>');
      if(g.isHighRisk)   flags.push('<span class="tag r">High balance</span>');
      const rc = g.isHighRisk ? 'row-r' : g.provOverdue||g.finalOverdue ? 'row-a' : '';
      return `<tr class="${{rc}}" data-gid="${{esc(g.id||'')}}" data-gname="${{esc(g.name||'')}}">
        <td><strong>${{esc(g.name)}}</strong><br><small style="color:var(--muted)">${{esc(g.id)}}</small></td>
        <td>${{esc(g.specialist||'—')}}</td>
        <td><span class="badge ${{statusBadge(g.provStatus)}}" title="${{esc(g.provRule||'')}}">${{esc(g.provStatus||'—')}}</span></td>
        <td class="num"><strong>${{currFull(g.outstanding)}}</strong></td>
        <td>${{flags.join(' ')}}</td>
      </tr>`;
    }}).join('')}}
    </tbody></table>`;
}}

// ── Mix charts ───────────────────────────────────────────────────
function renderMix(tArr) {{
  if(!tArr.length) return;

  // Provisional status mix
  const statusCnt = countBy(tArr, g=>g.provStatus||'Unknown');
  const statusOrder = ['Released','In Progress','Manual','Check','Not Sent','Annual'];
  const statusColors = {{'Released':'g','In Progress':'o','Manual':'a','Check':'a','Not Sent':'r','Annual':''}};
  renderBarChart('mix-status', statusOrder.map(s=>([s, statusCnt.get(s)||0, statusColors[s]||''])),
                 tArr.length);

  // Payment method mix
  const payCnt = countBy(tArr, g=>g.payMethod||'Unknown');
  const payArr = [...payCnt.entries()].sort((a,b)=>b[1]-a[1]).slice(0,6)
                   .map(([k,v])=>[k,v,'']);
  renderBarChart('mix-payment', payArr, tArr.length);

  // Exception mix
  const excData = [
    ['No Issue',       tArr.filter(g=>!g.isManual&&!g.hasOwls).length, 'g'],
    ['Manual Billing', tArr.filter(g=>g.isManual).length,              'a'],
    ['OWLS Issue',     tArr.filter(g=>g.hasOwls).length,               'r'],
    ['Both',           tArr.filter(g=>g.isManual&&g.hasOwls).length,   'r'],
  ].filter(x=>x[1]>0);
  renderBarChart('mix-exception', excData, tArr.length);
}}

function renderBarChart(elId, data, total) {{
  const el = document.getElementById(elId);
  el.innerHTML = `<ul class="bars">
    ${{data.map(([label,count,cls])=>{{
      const pct = total>0 ? Math.max(1,Math.round(count/total*100)) : 0;
      return `<li class="bar-row">
        <div class="bar-label" title="${{esc(label)}}">${{esc(label)}}</div>
        <div class="bar-track"><div class="bar-fill ${{cls}}" style="width:${{pct}}%"></div></div>
        <div class="bar-count">${{fmt(count)}}</div>
      </li>`;
    }}).join('')}}
  </ul>`;
}}

// ── Provisional / Final progress summaries ───────────────────────
function progressStats(arr, key) {{   // key = 'prov' | 'final'
  const items = arr.map(g=>g[key]).filter(s=>s && !s.notDue);   // annual billings are not due this month
  const total = items.length;
  const released = items.filter(s=>s.sent).length;
  const manual   = items.filter(s=>s.manual && !s.released).length;
  const owls     = items.filter(s=>s.owls).length;
  const overdue  = items.filter(s=>s.overdue).length;
  const inprog   = items.filter(s=>!s.sent && s.status==='In Progress').length;
  const check    = items.filter(s=>s.status==='Check').length;
  const notsent  = items.filter(s=>!s.sent).length;
  const pctDone  = total ? Math.round(released/total*100) : 0;
  return {{ total, released, manual, owls, overdue, inprog, notsent, check, pctDone }};
}}

function renderProgress(tArr) {{
  renderProgressPanel('prov-progress',  progressStats(tArr,'prov'),  'Provisional');
  renderProgressPanel('final-progress', progressStats(tArr,'final'), 'Final');
}}

function renderProgressPanel(elId, s, label) {{
  const el = document.getElementById(elId);
  if(!el) return;
  if(!s.total) {{ el.innerHTML = emptyHtml('—', 'No '+label.toLowerCase()+' rows found'); return; }}
  const stat = (lbl,val,cls)=>`<div class="pstat ${{cls||''}}"><div class="pstat-val">${{fmt(val)}}</div><div class="pstat-lbl">${{lbl}}</div></div>`;
  el.innerHTML = `
    <div class="prog-head">
      <div class="prog-pct">${{s.pctDone}}%<span> released / manual</span></div>
      <div class="prog-track"><div class="prog-done" style="width:${{s.pctDone}}%"></div></div>
      <div class="prog-cap">${{fmt(s.released)}} of ${{fmt(s.total)}} completed${{s.check?` · <strong style="color:#7D5A00">${{fmt(s.check)}} need a release-text check</strong>`:''}}</div>
    </div>
    <div class="pstat-grid">
      ${{stat('Released', s.released,'g')}}
      ${{stat('Not Sent', s.notsent,'a')}}
      ${{stat('Overdue',  s.overdue,'r')}}
      ${{stat('Manual',   s.manual,'a')}}
      ${{stat('OWLS',     s.owls,'a')}}
    </div>`;
}}

// ── Overdue tables (Provisional + Final, tracked separately) ──────
function renderOverdue(tArr, joined) {{
  const outOf = id => joined.find(x=>x.id===id)?.outstanding||0;

  // Provisional overdue — not sent, provisional date (col E) passed
  const prov = tArr.filter(g=>g.provOverdue)
    .sort((a,b)=>outOf(b.id)-outOf(a.id));
  setText('overdue-sub', prov.length+' overdue');
  ST.exp_provOverdue = prov;
  renderOverdueTable('overdue-tbl', prov, joined, 'prov');

  // Final overdue — not sent, final date (col G) passed (1st = next month)
  const fin = tArr.filter(g=>g.finalOverdue)
    .sort((a,b)=>outOf(b.id)-outOf(a.id));
  setText('notstarted-sub', fin.length+' overdue');
  ST.exp_finalOverdue = fin;
  renderOverdueTable('notstarted-tbl', fin, joined, 'final');
}}

function renderOverdueTable(elId, arr, joined, stream) {{
  const box = document.getElementById(elId);
  if(!arr.length) {{ box.innerHTML=emptyHtml('✅','None overdue — all sent or not yet due'); return; }}
  box.innerHTML = `<table>
    <thead><tr><th>Group</th><th>Specialist</th><th class="num">Due</th><th class="num">Outstanding</th><th>Flags</th></tr></thead>
    <tbody>
    ${{arr.map(g=>{{
      const out = joined.find(x=>x.id===g.id)?.outstanding||0;
      const s   = stream==='final' ? g.final : g.prov;
      const due = s && s.dueDay ? s.dueDay : '—';
      const flags=[];
      if(g.isManual)  flags.push('<span class="tag a">Manual</span>');
      if(g.hasOwls)   flags.push('<span class="tag a">OWLS</span>');
      const jr = joined.find(x=>x.id===g.id);
      const hi = jr && riskScore(jr)>=2;
      if(hi)          flags.push('<span class="tag r">High Bal</span>');
      if(s && s.status==='Check') flags.push('<span class="tag a" title="'+esc(s.rule)+'">Check release text</span>');
      const rc = hi?'row-r':'row-a';
      return `<tr class="${{rc}}" data-gid="${{esc(g.id||'')}}" data-gname="${{esc(g.name||'')}}">
        <td title="${{esc(s?.rule||'')}}"><strong>${{esc(g.name)}}</strong><br><small style="color:var(--muted)">${{esc(g.id)}}</small></td>
        <td>${{esc(g.specialist||'—')}}</td>
        <td class="num">${{due}}</td>
        <td class="num">${{currFull(out)}}</td>
        <td>${{flags.join(' ')}}</td>
      </tr>`;
  }}).join('')}}
    </tbody></table>`;
}}

function renderCriticalProvisionals(tArr, joined) {{
  const box = document.getElementById('critical-tbl');
  const outOf = id => joined.find(x=>x.id===id)?.outstanding||0;
  const data = tArr.filter(g=>g.criticalProvisional)
    .sort((a,b)=>outOf(b.id)-outOf(a.id));
  ST.exp_critical = data;
  setText('critical-sub',data.length+' critical');
  if(!data.length) {{ box.innerHTML=emptyHtml('✓','No critical provisionals'); return; }}
  box.innerHTML=`<table><thead><tr><th>Group</th><th>Internal Account Manager</th>
    <th class="num">Provisional Date</th><th class="num">Final Date</th>
    <th class="num">Outstanding</th><th>Notes</th></tr></thead><tbody>
    ${{data.map(g=>`<tr class="row-r" data-gid="${{esc(g.id||'')}}" data-gname="${{esc(g.name||'')}}"><td><strong>${{esc(g.name)}}</strong><br><small>${{esc(g.id)}}</small></td>
      <td>${{esc(g.accountManager||g.specialist||'—')}}</td>
      <td class="num">${{g.prov?.dueDay||'—'}}</td><td class="num">${{g.final?.dueDay||'—'}}</td>
      <td class="num"><strong>${{currFull(outOf(g.id))}}</strong></td><td>${{esc(g.prov?.notes||g.notes||'')}}</td></tr>`).join('')}}
    </tbody></table>`;
}}

// ── Group Balance Summary ─────────────────────────────────────────
const GBS_COLS=[
  {{l:'Group ID',   k:'id'}},{{l:'Group Name',k:'name'}},
  {{l:'Internal Account Manager',k:'accountManager'}},
  {{l:'Live',       k:'live'}},{{l:'Cancelled',k:'cancelled'}},{{l:'Other Status',k:'pending'}},
  {{l:'Total Pols', k:'total'}},{{l:'Premium',  k:'premium'}},
  {{l:'Outstanding',k:'outstanding'}},{{l:'% of Prem',k:'pct'}},{{l:'Risk',k:'risk'}},
  ...PRODUCTS.flatMap(p=>[
    {{l:p+' Live',k:'product|'+p+'|live'}},
    {{l:p+' Cancelled/NTU',k:'product|'+p+'|cancelled'}}
  ])
];

function renderGBS() {{
  if(!ST.owls) return;
  applyGBSsort();
}}

function renderGBSLive() {{
  if(!ST.owls) return;
  renderGBSLiveTable([...ST.gbsLiveData].sort((a,b)=>b.outstanding-a.outstanding));
}}

function filterGBS() {{
  const q = document.getElementById('gbs-search').value.toLowerCase();
  const data = q ? ST.gbsData.filter(g=>(g.id+' '+g.name).toLowerCase().includes(q))
                 : ST.gbsData;
  renderGBStable(sortedData(data));
}}

function filterGBSLive() {{
  const q = document.getElementById('gbs-live-search').value.toLowerCase();
  const data = q ? ST.gbsLiveData.filter(g=>(g.id+' '+g.name).toLowerCase().includes(q)) : ST.gbsLiveData;
  renderGBSLiveTable([...data].sort((a,b)=>b.outstanding-a.outstanding));
}}

function applyGBSsort() {{ renderGBStable(sortedData(ST.gbsData)); }}

function sortedData(data) {{
  const k = GBS_COLS[ST.gbsSortCol].k;
  return [...data].sort((a,b)=>{{
    let av = gbsValue(a,k), bv = gbsValue(b,k);
    if(typeof av==='number') return ST.gbsSortAsc?av-bv:bv-av;
    return ST.gbsSortAsc?String(av).localeCompare(String(bv)):String(bv).localeCompare(String(av));
  }});
}}

function gbsValue(g,k) {{
  if(k==='total') return g.total ?? (g.live+g.cancelled);
  if(k==='risk') return riskScore(g);
  if(k==='pct') return g.premium ? g.outstanding/g.premium : 0;
  if(k.startsWith('product|')) {{
    const [,product,bucket]=k.split('|'); return g.products?.[product]?.[bucket]||0;
  }}
  return g[k]??'';
}}

// FIX 6: risk = % of premium. Critical >201%, High 101-200%, Medium 50-100%, Low <50%
// Bands apply to balances owing AND in credit (Natascha, Jun 2026):
// 50–100% Medium, 101–200% High, over 201% Critical; 49% and below is not a concern.
function riskLevel(g) {{
  if (!g.premium || g.premium <= 0) return g.outstanding !== 0 ? 'Review' : 'Low';
  const pct = Math.abs(g.outstanding / g.premium) * 100;
  if (pct > 201) return 'Critical';
  if (pct > 100) return 'High';
  if (pct >= 50)  return 'Medium';
  return 'Low';
}}
function riskOf(g) {{
  const lvl = riskLevel(g);
  return (g.outstanding < 0 && lvl!=='Low') ? lvl+' (credit)' : lvl;
}}
function riskPct(g) {{
  if (!g.premium || g.premium <= 0) return '—';
  return Math.round((g.outstanding / g.premium) * 100) + '%';
}}
function riskScore(g) {{
  const r = riskLevel(g);
  return r==='Critical'?4:r==='High'?3:r==='Medium'?2:r==='Review'?1:0;
}}

function gbsSort(idx) {{
  if(ST.gbsSortCol===idx) ST.gbsSortAsc=!ST.gbsSortAsc;
  else {{ST.gbsSortCol=idx; ST.gbsSortAsc=idx<5;}}
  const q = document.getElementById('gbs-search').value.toLowerCase();
  const data = q ? ST.gbsData.filter(g=>(g.id+' '+g.name).toLowerCase().includes(q)) : ST.gbsData;
  renderGBStable(sortedData(data));
}}

function renderGBStable(data) {{
  const box = document.getElementById('gbs-tbl');
  if(!data.length) {{ box.innerHTML=emptyHtml('🔍','No matching groups'); return; }}
  const heads = GBS_COLS.map((c,i)=>{{
    const arrow = i===ST.gbsSortCol?(ST.gbsSortAsc?' ▲':' ▼'):'';
    return `<th onclick="gbsSort(${{i}})">${{c.l}}${{arrow}}</th>`;
  }}).join('');
  const rows = data.map(g=>{{
    const total=g.total ?? (g.live+g.cancelled);
    const risk=riskLevel(g), riskLbl=riskOf(g);
    const rb = risk==='Critical'?'b-r':risk==='High'?'b-r':risk==='Medium'?'b-a':risk==='Review'?'b-a':'b-g';
    const rc = risk==='Critical'||risk==='High'?'row-r':risk==='Medium'?'row-a':'';
    return `<tr class="${{rc}}" data-gid="${{esc(g.id||'')}}" data-gname="${{esc(g.name||'')}}">
      <td>${{esc(g.id||'—')}}</td>
      <td>${{esc(g.name||'—')}}</td>
      <td>${{esc(g.accountManager||'Not available on tracker')}}</td>
      <td class="num">${{fmt(g.live)}}</td>
      <td class="num">${{fmt(g.cancelled)}}</td>
      <td class="num" title="${{esc(otherStatusText(g))}}">${{fmt(g.pending||0)}}</td>
      <td class="num">${{fmt(total)}}</td>
      <td class="num">${{currFull(g.premium)}}</td>
      <td class="num"><strong>${{currFull(g.outstanding)}}</strong></td>
      <td class="num">${{riskPct(g)}}</td>
      <td><span class="badge ${{rb}}">${{riskLbl}}</span></td>
      ${{PRODUCTS.flatMap(p=>[g.products?.[p]?.live||0,g.products?.[p]?.cancelled||0])
        .map(v=>`<td class="num">${{fmt(v)}}</td>`).join('')}}
    </tr>`;
  }}).join('');
  box.innerHTML=`<table><thead><tr>${{heads}}</tr></thead><tbody>${{rows}}</tbody></table>`;
}}

function renderGBSLiveTable(data) {{
  const box=document.getElementById('gbs-live-tbl');
  if(!data.length) {{ box.innerHTML=emptyHtml('🔍','No matching groups'); return; }}
  const heads=GBS_COLS.map(c=>`<th>${{c.l}}</th>`).join('');
  const rows=data.map(g=>{{
    const risk=riskLevel(g), riskLbl=riskOf(g), rb=risk==='Critical'||risk==='High'?'b-r':risk==='Medium'||risk==='Review'?'b-a':'b-g';
    const rc=risk==='Critical'||risk==='High'?'row-r':risk==='Medium'?'row-a':'';
    return `<tr class="${{rc}}" data-gid="${{esc(g.id||'')}}" data-gname="${{esc(g.name||'')}}"><td>${{esc(g.id||'—')}}</td><td>${{esc(g.name||'—')}}</td>
      <td>${{esc(g.accountManager||'Not available on tracker')}}</td><td class="num">${{fmt(g.live)}}</td>
      <td class="num">${{fmt(g.cancelled)}}</td><td class="num" title="${{esc(otherStatusText(g))}}">${{fmt(g.pending||0)}}</td><td class="num">${{fmt(g.total??g.live+g.cancelled)}}</td><td class="num">${{currFull(g.premium)}}</td>
      <td class="num"><strong>${{currFull(g.outstanding)}}</strong></td><td class="num">${{riskPct(g)}}</td>
      <td><span class="badge ${{rb}}">${{riskLbl}}</span></td>
      ${{PRODUCTS.flatMap(p=>[g.products?.[p]?.live||0,g.products?.[p]?.cancelled||0]).map(v=>`<td class="num">${{fmt(v)}}</td>`).join('')}}</tr>`;
  }}).join('');
  box.innerHTML=`<table><thead><tr>${{heads}}</tr></thead><tbody>${{rows}}</tbody></table>`;
}}

// ── OWLS-only groups ──────────────────────────────────────────────
function renderOwlsOnly() {{
  const box = document.getElementById('owls-only-tbl');
  const data = ST.owlsOnly || [];
  if(!ST.owls || !ST.tracker) {{
    box.innerHTML=emptyHtml('🔗','Upload both files to see unmatched OWLS groups');
    return;
  }}
  setText('owls-only-sub', data.length+' groups');
  if(!data.length) {{ box.innerHTML=emptyHtml('✅','All OWLS groups are matched to the tracker'); return; }}
  const sorted = [...data].sort((a,b)=>b.outstanding-a.outstanding);
  box.innerHTML=`<table>
    <thead><tr><th>Group ID</th><th>Group Name</th><th>Internal Account Manager</th><th class="num">Live</th>
    <th class="num">Cancelled</th><th class="num">Outstanding</th><th class="num">% of Prem</th><th>Risk</th></tr></thead>
    <tbody>
    ${{sorted.map(g=>{{
      const risk=riskLevel(g), riskLbl=riskOf(g);
      const rb=risk==='Critical'||risk==='High'?'b-r':risk==='Medium'?'b-a':'b-g';
      const rc=risk==='Critical'||risk==='High'?'row-r':risk==='Medium'?'row-a':'';
      return `<tr class="${{rc}}" data-gid="${{esc(g.id||'')}}" data-gname="${{esc(g.name||'')}}">
        <td>${{esc(g.id||'—')}}</td>
        <td>${{esc(g.name||'—')}}</td>
        <td>${{esc(g.accountManager||'Not available on tracker')}}</td>
        <td class="num">${{fmt(g.live)}}</td>
        <td class="num">${{fmt(g.cancelled)}}</td>
        <td class="num"><strong>${{currFull(g.outstanding)}}</strong></td>
        <td class="num">${{riskPct(g)}}</td>
        <td><span class="badge ${{rb}}">${{riskLbl}}</span></td>
      </tr>`;
    }}).join('')}}
    </tbody></table>`;
}}

// ══════════════════════════════════════════════════════════════════
//  Excel export (styled .xls — opens in Excel with the dashboard look)
// ══════════════════════════════════════════════════════════════════
function xesc(s){{ return String(s===null||s===undefined?'':s)
  .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }}
function todayStr(){{ return new Date().toISOString().slice(0,10); }}

// risk → cell background/colour matching the dashboard
function riskFill(risk){{
  if(risk==='Critical'||risk==='High') return {{bg:'#FFCCCC',color:'#900000'}};
  if(risk==='Medium'||risk==='Review') return {{bg:'#FFF2CC',color:'#7A5C00'}};
  return {{bg:'#E2EFDA',color:'#375623'}};
}}

// headers:[{{l,align}}]  rows: array of arrays of cells {{v,align,bg,color,bold}}
function buildXLS(title, headers, rows){{
  const head = headers.map(h=>`<th style="background:#2C2C2C;color:#fff;font-weight:bold;`+
    `border:1px solid #555;padding:6px 9px;text-align:${{h.align||'left'}};white-space:nowrap">`+
    `${{xesc(h.l)}}</th>`).join('');
  const body = rows.map(r=>'<tr>'+r.map(c=>{{
    const st=['border:1px solid #d9d9d9','padding:4px 9px','mso-number-format:\\\\@'];
    st.push('text-align:'+(c.align||'left'));
    if(c.bg) st.push('background:'+c.bg);
    if(c.color) st.push('color:'+c.color);
    if(c.bold) st.push('font-weight:bold');
    return `<td style="${{st.join(';')}}">${{xesc(c.v)}}</td>`;
  }}).join('')+'</tr>').join('');
  return `<html xmlns:o="urn:schemas-microsoft-com:office:office" `+
    `xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">`+
    `<head><meta charset="utf-8"><!--[if gte mso 9]><xml><x:ExcelWorkbook><x:ExcelWorksheets>`+
    `<x:ExcelWorksheet><x:Name>${{xesc(title.slice(0,28))}}</x:Name><x:WorksheetOptions>`+
    `<x:DisplayGridlines/></x:WorksheetOptions></x:ExcelWorksheet></x:ExcelWorksheets>`+
    `</x:ExcelWorkbook></xml><![endif]-->`+
    `<style>table{{border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt}}</style></head>`+
    `<body><table><tr><td colspan="${{headers.length}}" style="background:#FE5E00;color:#fff;`+
    `font-weight:bold;font-size:14pt;padding:9px">${{xesc(title)}} &nbsp;—&nbsp; ${{todayStr()}}</td></tr></table>`+
    `<table><thead><tr>${{head}}</tr></thead><tbody>${{body}}</tbody></table></body></html>`;
}}

function downloadXLS(filename, html){{
  const blob=new Blob(['\\ufeff'+html],{{type:'application/vnd.ms-excel;charset=utf-8;'}});
  const a=document.createElement('a');
  a.href=URL.createObjectURL(blob); a.download=filename; document.body.appendChild(a);
  a.click(); setTimeout(()=>{{document.body.removeChild(a);URL.revokeObjectURL(a.href);}},1500);
}}

const outById = id => (ST.joined||[]).find(x=>x.id===id)?.outstanding || 0;

function makeReport(sheetName,title,headers,rows) {{ return {{sheetName,title,headers,rows}}; }}

function appendReport(wb, report) {{
  const aoa=[[report.title+' - '+todayStr()],[],report.headers,...report.rows];
  const ws=XLSX.utils.aoa_to_sheet(aoa);
  const lastCol=XLSX.utils.encode_col(Math.max(report.headers.length-1,0));
  ws['!autofilter']={{ref:`A3:${{lastCol}}${{Math.max(3,aoa.length)}}`}};
  ws['!cols']=report.headers.map((h,i)=>{{
    const longest=Math.max(String(h).length,...report.rows.slice(0,300).map(r=>String(r[i]??'').length));
    return {{wch:Math.max(10,Math.min(42,longest+2))}};
  }});
  for(let r=3;r<aoa.length;r++) for(let c=0;c<report.headers.length;c++) {{
    const cell=ws[XLSX.utils.encode_cell({{r,c}})]; if(!cell) continue;
    const h=report.headers[c];
    if(/% of Premium/.test(h) && typeof cell.v==='number') cell.z='0.0%';
    else if(/Premium|Outstanding|Balance/.test(h) && typeof cell.v==='number') cell.z='"R"#,##0.00';
    else if(/Live|Cancelled|Total Pol|Count/.test(h) && typeof cell.v==='number') cell.z='#,##0';
  }}
  XLSX.utils.book_append_sheet(wb,ws,report.sheetName.slice(0,31).replace(/[\\\/?*\[\]:]/g,'-'));
}}

function downloadReports(filename,reports) {{
  const wb=XLSX.utils.book_new();
  reports.forEach(r=>appendReport(wb,r));
  XLSX.writeFile(wb,filename,{{compression:true}});
}}

function actionsReport() {{
  const data=ST.exp_actions||[];
  return makeReport('Immediate Actions','Immediate Action List',
    ['Group','Group ID','Internal Account Manager','Provisional Status','Outstanding','Flags','Tracker Notes','Notes'],
    data.map(g=>{{
      const flags=[]; if(g.provOverdue)flags.push('Prov overdue'); if(g.finalOverdue)flags.push('Final overdue');
      if(g.isManual)flags.push('Manual'); if(g.hasOwls)flags.push('OWLS'); if(g.isHighRisk)flags.push('High balance');
      return [g.name,g.id,g.accountManager||g.specialist||'',g.provStatus||'',outById(g.id),flags.join(', '),g.notes||'',teamNote(g.id)];
    }}));
}}

function overdueReport(arr,stream,title,dueLabel,sheetName) {{
  return makeReport(sheetName,title,
    ['Group','Group ID','Internal Account Manager',dueLabel,'Outstanding','Manual','OWLS','Status','Rule Applied','Tracker Notes','Notes'],
    (arr||[]).map(g=>{{ const s=stream==='final'?g.final:g.prov;
      return [g.name,g.id,g.accountManager||g.specialist||'',s?.dueDay||'',outById(g.id),g.isManual?'Yes':'',g.hasOwls?'Yes':'',s?.status||'',s?.rule||'',s?.notes||g.notes||'',teamNote(g.id)];
    }}));
}}

function criticalReport() {{
  return makeReport('Critical Provisionals','Critical Provisionals',
    ['Group','Group ID','Internal Account Manager','Provisional Date','Final Date','Outstanding','Rule Applied','Tracker Notes','Notes'],
    (ST.exp_critical||[]).map(g=>[g.name,g.id,g.accountManager||g.specialist||'',g.prov?.dueDay||'',g.final?.dueDay||'',outById(g.id),g.prov?.rule||'',g.prov?.notes||g.notes||'',teamNote(g.id)]));
}}

function provisionalsReleasedReport() {{
  const data=ST.tracker?[...ST.tracker.values()].filter(g=>g.provSent):[];
  return makeReport('Provisionals Released','Provisionals Released',
    ['Group','Group ID','Internal Account Manager','Provisional Date','Status','Release Detail','Rule Applied','OWLS','Tracker Notes','Notes'],
    data.map(g=>[g.name,g.id,g.accountManager||g.specialist||'',g.prov?.dueDay||'',g.provStatus||'',g.prov?.release||'',g.prov?.rule||'',g.prov?.owls?'Yes':'',g.prov?.notes||g.notes||'',teamNote(g.id)]));
}}

function finalsReleasedReport() {{
  const data=ST.tracker?[...ST.tracker.values()].filter(g=>g.finalSent):[];
  return makeReport('Finals Released','Finals Released',
    ['Group','Group ID','Internal Account Manager','Final Date','Status','Release Detail','Rule Applied','OWLS','Tracker Notes','Notes'],
    data.map(g=>[g.name,g.id,g.accountManager||g.specialist||'',g.final?.dueDay||'',g.finalStatus||'',g.final?.release||'',g.final?.rule||'',g.final?.owls?'Yes':'',g.final?.notes||g.notes||'',teamNote(g.id)]));
}}

function owlsOnlyReport() {{
  const data=[...(ST.owlsOnly||[])].sort((a,b)=>b.outstanding-a.outstanding);
  return makeReport('OWLS Not on Tracker','Groups in OWLS not on Billing Tracker',
    ['Group ID','Group Name','Internal Account Manager','Live','Cancelled / NTU','Total Policies','Premium','Outstanding','% of Premium','Risk','Notes'],
    data.map(g=>[g.id,g.name,g.accountManager||'Not available on tracker',g.live,g.cancelled,g.total??g.live+g.cancelled,g.premium,g.outstanding,g.premium?g.outstanding/g.premium:'',riskOf(g),teamNote(g.id)]));
}}

function otherStatusText(g) {{
  const o=g.otherStatuses||{{}}; const k=Object.keys(o);
  return k.length ? k.map(s=>s+': '+o[s]).join('; ') : '';
}}

function rulesReport() {{
  const p=ST.period||{{}};
  const rows=[
    ['Released','Billing Released (col L) shows the checking-file text, e.g. "Template Report Checking (StratumBillingsSummary): 2026/06/02", a date, "Yes", or the word "released".'],
    ['Manual','"manual" with sent/released in Billing Released, Notes or Manual/OWLS reason (e.g. "Manual Released", "Manual sent"). Counts as released. "Will send manual" does not.'],
    ['OWLS issue','The word "OWLS" in Billing Released, Notes or Manual/OWLS reason. A system-issue tag only; it does not mark the billing as sent.'],
    ['Annual','"Annual Billing" in Billing Released or Notes. Not due: annual billings are released in December through a separate process outside the tracker. Never overdue.'],
    ['Check','Billing Released has text that is not a release (e.g. "Billing not pulling members details"). Treated as not released.'],
    ['Not Sent / In Progress','No release evidence. In Progress when Notes or the reason column has text.'],
    ['Provisional overdue','Not released and the provisional day (col E) in the tracker month has passed.'],
    ['Final overdue','Not released and the final day (col G) has passed. Finals on the 1st fall in the following month.'],
    ['Critical provisional','Provisional not released and both the provisional and final dates have passed.'],
    ['Balance risk','Outstanding or credit as % of premium: 50–100% Medium, 101–200% High, over 201% Critical. 49% and below is not flagged.'],
    ['Tracker month used',(p.month!==undefined? MONTHS[p.month].replace(/^./,c=>c.toUpperCase())+' '+p.year:'')+(p.fromName===false?' (not in file name; chosen or defaulted)':' (from file name)')],
  ];
  return makeReport('Rules','How this report classifies billings',['Rule','Definition','Notes'],rows.map(r=>[...r,'']));
}}

function gbsReport(data,title,sheetName) {{
  const headers=['Group ID','Group Name','Internal Account Manager','Live','Cancelled / NTU','Other Status','Total Policies','Premium','Outstanding','% of Premium','Risk',
    ...PRODUCTS.flatMap(p=>[p+' Live',p+' Cancelled / NTU']),'Notes'];
  const rows=(data||[]).map(g=>[g.id,g.name,g.accountManager||'Not available on tracker',g.live,g.cancelled,otherStatusText(g),g.total??g.live+g.cancelled,
    g.premium,g.outstanding,g.premium?g.outstanding/g.premium:'',riskOf(g),
    ...PRODUCTS.flatMap(p=>[g.products?.[p]?.live||0,g.products?.[p]?.cancelled||0]),teamNote(g.id)]);
  return makeReport(sheetName,title,headers,rows);
}}

// ── 1. Immediate Action List ──
function exportActions(){{
  const report=actionsReport();
  if(!report.rows.length) return alert('Nothing to export yet.');
  downloadReports('BOCC Immediate Action List '+todayStr()+'.xlsx',[report]);
}}

// ── 2/3. Overdue tables ──
function exportOverdue(arr, stream, title, dueLbl, fname){{
  if(!arr || !arr.length) return alert('Nothing overdue to export.');
  downloadReports(fname+' '+todayStr()+'.xlsx',[overdueReport(arr,stream,title,dueLbl,title.slice(0,31))]);
}}
function exportProvOverdue(){{ exportOverdue(ST.exp_provOverdue,'prov','Provisional Overdue','Prov Date (col E)','BOCC Provisional Overdue'); }}
function exportFinalOverdue(){{ exportOverdue(ST.exp_finalOverdue,'final','Final Overdue','Final Date (col G)','BOCC Final Overdue'); }}
function exportCriticalProvisionals(){{
  const report=criticalReport(); if(!report.rows.length) return alert('No critical provisionals to export.');
  downloadReports('BOCC Critical Provisionals '+todayStr()+'.xlsx',[report]);
}}

// ── 4. Groups in OWLS not on Tracker ──
function exportOwlsOnly(){{
  const report=owlsOnlyReport(); if(!report.rows.length) return alert('No unmatched OWLS groups to export.');
  downloadReports('BOCC Groups in OWLS not on Tracker '+todayStr()+'.xlsx',[report]);
}}

// ── 5. Group Balance Summary (OWLS) → Excel with dashboard look ──
function exportGBS(){{
  const data=sortedData(ST.gbsData||[]);
  if(!data.length) return alert('No OWLS data to export.');
  downloadReports('BOCC Group Balance Summary '+todayStr()+'.xlsx',[gbsReport(data,'Group Balance Summary (OWLS)','Group Balance Summary')]);
}}

function exportGBSLive(){{
  const data=[...(ST.gbsLiveData||[])].sort((a,b)=>b.outstanding-a.outstanding);
  if(!data.length) return alert('No OWLS data to export.');
  downloadReports('BOCC Group Balance Summary Live '+todayStr()+'.xlsx',[gbsReport(data,'Group Balance Summary (Live Policies Only)','GBS Live Only')]);
}}

// ── Export all 5 daily reports at once ──
function exportAllReports(){{
  if(!ST.tracker && !ST.owls) return alert('Upload the files first — nothing to export yet.');
  const reports=[
    actionsReport(),
    overdueReport(ST.exp_provOverdue,'prov','Provisional Overdue','Prov Date (col E)','Provisional Overdue'),
    criticalReport(),
    provisionalsReleasedReport(),
    overdueReport(ST.exp_finalOverdue,'final','Final Overdue','Final Date (col G)','Final Overdue'),
    finalsReleasedReport(),
    owlsOnlyReport(),
    gbsReport(sortedData(ST.gbsData||[]),'Group Balance Summary (OWLS)','Group Balance Summary'),
    gbsReport([...(ST.gbsLiveData||[])].sort((a,b)=>b.outstanding-a.outstanding),'Group Balance Summary (Live Policies Only)','GBS Live Only')
  ];
  reports.push(...teamReports(), rulesReport());
  downloadReports('BOCC Daily Reports '+todayStr()+'.xlsx',reports);
}}

// ══════════════════════════════════════════════════════════════════
//  Utilities
// ══════════════════════════════════════════════════════════════════
function parseDate(v) {{
  if(!v) return null;
  if(v instanceof Date) {{ const d=new Date(v); d.setHours(0,0,0,0); return isNaN(d)?null:d; }}
  const s=String(v).trim();
  if(!s||s==='None'||s==='null'||s==='') return null;
  const p=s.split(/[\\/\\-]/);
  if(p.length===3){{
    const y=parseInt(p[0]),m=parseInt(p[1])-1,d=parseInt(p[2]);
    if(!isNaN(y)&&!isNaN(m)&&!isNaN(d)) return new Date(y,m,d);
  }}
  const dt=new Date(s); return isNaN(dt.getTime())?null:dt;
}}

function str(v)     {{ return (v===null||v===undefined)?'':String(v).trim(); }}
function toNum(v)   {{ if(!v&&v!==0) return 0; const n=parseFloat(String(v).replace(/[^\\d.\\-]/g,'')); return isNaN(n)?0:n; }}
function fmt(n)     {{ return Number(n).toLocaleString('en-ZA'); }}
function currency(n){{ const a=Math.abs(n); if(a>=1e6)return'R'+(n/1e6).toFixed(1)+'M'; if(a>=1000)return'R'+(n/1000).toFixed(0)+'K'; return'R'+n.toFixed(0); }}
function currFull(n){{ return'R '+n.toLocaleString('en-ZA',{{minimumFractionDigits:2,maximumFractionDigits:2}}); }}
function esc(s)     {{ return String(s??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;'); }}
function setText(id,v){{ const el=document.getElementById(id); if(el)el.textContent=v; }}
function emptyHtml(icon,txt,sub=''){{
  return`<div class="empty"><div class="empty-icon">${{icon}}</div><div class="empty-txt">${{txt}}</div>${{sub?`<div class="empty-sub">${{sub}}</div>`:'' }}</div>`;
}}
function countBy(arr,fn){{
  const m=new Map();
  for(const x of arr){{ const k=fn(x); m.set(k,(m.get(k)||0)+1); }}
  return m;
}}
function statusBadge(s){{ return (s==='Released'||s==='Final Sent')?'b-g':s==='In Progress'?'b-b':s==='Manual'?'b-a':s==='Not Sent'?'b-r':'b-a'; }}
function splitCSV(line){{
  const out=[];let cur='',inQ=false;
  for(let i=0;i<line.length;i++){{
    const c=line[i];
    if(c==='"')inQ=!inQ;
    else if(c===','&&!inQ){{out.push(cur);cur='';}}
    else cur+=c;
  }}
  out.push(cur);return out;
}}

function markDZ(dzId,lblId,fname) {{
  document.getElementById(dzId).classList.add('loaded');
  const lbl=document.getElementById(lblId);
  lbl.textContent='✓ '+fname.slice(0,40)+(fname.length>40?'…':'');
  lbl.style.display='block';
}}

// ── Overlay ───────────────────────────────────────────────────────
function showOv(msg,pct){{
  document.getElementById('overlay').classList.add('on');
  document.getElementById('ov-sub').textContent=msg;
  document.getElementById('prog-bar').style.width=(pct||0)+'%';
}}
function updateOv(msg,pct){{
  document.getElementById('ov-sub').textContent=msg;
  if(pct!==undefined) document.getElementById('prog-bar').style.width=pct+'%';
}}
function hideOv(){{
  document.getElementById('prog-bar').style.width='100%';
  setTimeout(()=>document.getElementById('overlay').classList.remove('on'),250);
}}

{team_js}
</script>
</body>
</html>
"""

os.makedirs(os.path.dirname(OUTPUT_PATH), exist_ok=True)
with open(OUTPUT_PATH, "w", encoding="utf-8") as f:
    f.write(HTML)

kb = os.path.getsize(OUTPUT_PATH)/1024
print(f"\n{'='*60}")
print(f"  DONE: {OUTPUT_PATH}")
print(f"  Size: {kb:.0f} KB — fully self-contained")
print(f"{'='*60}")
