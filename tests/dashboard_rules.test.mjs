// Regression tests for the BOCC dashboard rules.
// Usage: node tests/dashboard_rules.test.mjs "<built dashboard.html>" [tracker.xlsx owls.xlsx]
import fs from "node:fs";
import vm from "node:vm";
import assert from "node:assert/strict";

export function loadDashboard(htmlPath) {
  const html = fs.readFileSync(htmlPath, "utf8");
  const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map((m) => m[1]);
  const el = () => ({ value: "", disabled: false, innerHTML: "", textContent: "", style: {}, className: "",
    classList: { add() {}, remove() {} }, addEventListener() {}, click() {} });
  const els = new Map();
  const ctx = vm.createContext({ console, setTimeout: (f) => f(), clearTimeout() {}, Blob, URL, Date, Math, Intl,
    FileReader: class {}, alert: (m) => { throw new Error("alert: " + m); },
    document: { body: { appendChild() {}, removeChild() {} }, createElement: el,
      getElementById(id) { if (!els.has(id)) els.set(id, el()); return els.get(id); } } });
  ctx.window = ctx; ctx.globalThis = ctx;
  vm.runInContext(scripts[0], ctx);
  vm.runInContext(`${scripts.at(-1)}\n;globalThis.__t={ST,parseTracker,parseOWLSxlsx,joinAndRender,riskOf,riskLevel,riskScore,dayNum:typeof dayNum!=='undefined'?dayNum:null,classifyRelease:typeof classifyRelease!=='undefined'?classifyRelease:null,trackerPeriod,rulesReport:typeof rulesReport!=='undefined'?rulesReport:null};`, ctx);
  return { api: ctx.__t, XLSX: ctx.XLSX, els };
}

const [htmlPath, trackerPath, owlsPath] = process.argv.slice(2);
const { api, XLSX, els } = loadDashboard(htmlPath);
const C = api.classifyRelease;
let n = 0; const t = (name, fn) => { fn(); n++; console.log("ok -", name); };

t("checking-file text is released", () => {
  const r = C("Template Report Checking (StratumBillingsSummary): 2026/06/02", "", "");
  assert.equal(r.status, "Released"); assert.equal(r.sent, true); assert.equal(r.manual, false);
});
t("a date in Billing Released is released", () => {
  assert.equal(C(new Date(2026, 5, 8), "", "").status, "Released");
  assert.equal(C("2026/06/08", "", "").status, "Released");
});
t("Manual Released is manual and sent", () => {
  const r = C("Manual Released", "", ""); assert.equal(r.status, "Manual"); assert.equal(r.sent, true);
});
t("manual sent in notes counts", () => {
  assert.equal(C("", "Manual Sent - Billing not generating on Owls", "").status, "Manual");
  assert.equal(C("No - manual sent", "", "").status, "Manual");
  assert.equal(C("Manual", "Manual billing released", "").status, "Manual");
});
t("'will send manual' is NOT sent", () => {
  const r = C("", "Will send manual - Proforma Billing did not generate", "");
  assert.equal(r.sent, false); assert.equal(r.status, "In Progress");
});
t("'needs manual check' is NOT sent", () => assert.equal(C("", "needs manual check", "").sent, false));
t("No / blank are not released", () => {
  assert.equal(C("No", "", "").status, "Not Sent");
  assert.equal(C("", "", "").status, "Not Sent");
  assert.equal(C("No Active members on the group", "", "").sent, false);
});
t("unrecognised release text needs a check and is not sent", () => {
  const r = C("Billing not pulling members details", "", ""); assert.equal(r.status, "Check"); assert.equal(r.sent, false);
});
t("'ready to Release' in notes is not released", () => assert.equal(C("", "Pro-forma ready to Release 2026/05/05", "").sent, false));
t("OWLS is a tag and does not mark sent", () => {
  const r = C("", "Owls issues - billing not pulling", ""); assert.equal(r.owls, true); assert.equal(r.sent, false);
  assert.equal(C("Manual Released", "", "OWLS issue").owls, true);
  assert.equal(C("", "Bowlsworth group", "").owls, false);
});
t("annual billing is not due and never overdue", () => {
  const r = C("No", "Annual Billing", ""); assert.equal(r.status, "Annual"); assert.equal(r.notDue, true); assert.equal(r.sent, false);
  assert.equal(C("Annual Billing", "Annual Billing", "").status, "Annual");
  assert.equal(C("Manual Released", "Annual Billing", "").status, "Manual");
});
t("every classification explains itself", () => {
  for (const args of [["Manual Released","",""],["No","",""],["x","",""],["","",""]]) assert.ok(C(...args).rule.length > 5);
});
t("dayNum reads 07th and never the year of a full date", () => {
  assert.equal(api.dayNum("07th"), 7); assert.equal(api.dayNum("1st"), 1);
  assert.equal(api.dayNum("2026/03/05"), 5); assert.equal(api.dayNum(new Date(2026, 2, 5)), 5);
});
t("risk bands cover credit balances", () => {
  assert.equal(api.riskOf({ premium: 2000, outstanding: 2000 }), "Medium");
  assert.equal(api.riskOf({ premium: 2000, outstanding: 2100 }), "High");
  assert.equal(api.riskOf({ premium: 2000, outstanding: 5000 }), "Critical");
  assert.equal(api.riskOf({ premium: 2000, outstanding: 900 }), "Low");
  assert.equal(api.riskOf({ premium: 2000, outstanding: -1500 }), "Medium (credit)");
  assert.equal(api.riskOf({ premium: 2000, outstanding: -900 }), "Low");
  assert.ok(api.riskScore({ premium: 2000, outstanding: -4100 }) >= 2);
});
t("tracker month: from name, else flagged", () => {
  const a = api.trackerPeriod("Billing Tracker - June 2026.xlsx"); assert.equal(a.month, 5); assert.equal(a.fromName, true);
  assert.equal(api.trackerPeriod("Billing Tracker.xlsx").fromName, false);
});
t("synthetic tracker end-to-end", () => {
  const hdr = ["policygroup_policygroupid","policygroup_policygroupname","policygroup_website","policygroup_internalaccountmanager",
    "provisional billing date","x","final invoice date","x","x","policygroup_paymentmethod","x","billing released (dates only)","notes (manual","manual / owls reason"];
  const rows = [
    ["PG1","Released Co","","anna","05th","","01st","","","Group Debit","","Template Report Checking (StratumBillingsSummary): 2026/06/02","",""],
    ["PG2","Manual Co","","anna","05th","","01st","","","Group Debit","","Manual Released","",""],
    ["PG3","Late Co","","ben","05th","","01st","","","Group Debit","","No","Will send manual",""],
    ["PG4","Owls Co","","ben","05th","","01st","","","Group Debit","","","Owls issues",""],
    ["PG5","Annual Co","","ben","05th","","01st","","","Group Debit","","No","Annual Billing",""],
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([hdr, ...rows]), "Provisional Billings");
  const tr = api.parseTracker(wb, "Billing Tracker - June 2026.xlsx");
  assert.equal(tr.get("PG1").provSent, true); assert.equal(tr.get("PG2").provManual, true);
  assert.equal(tr.get("PG3").provSent, false); assert.equal(tr.get("PG3").provOverdue, true);
  assert.equal(tr.get("PG4").hasOwls, true); assert.equal(tr.get("PG4").provSent, false);
  assert.equal(tr.get("PG5").provOverdue, false); assert.equal(tr.get("PG5").provStatus, "Annual");
  api.ST.tracker = tr; api.ST.owls = null; api.joinAndRender();
  assert.match(els.get("period-warn").innerHTML, /in the past/);
});

if (trackerPath && owlsPath) {
  const wb = XLSX.read(fs.readFileSync(trackerPath), { type: "buffer", cellDates: true });
  const tr = api.parseTracker(wb, trackerPath);
  const owls = api.parseOWLSxlsx(fs.readFileSync(owlsPath));
  api.ST.tracker = tr; api.ST.owls = owls; api.joinAndRender();
  const arr = [...tr.values()];
  const cnt = (f) => arr.filter(f).length;
  console.log(JSON.stringify({ groups: tr.size, provSent: cnt(g => g.provSent), provManual: cnt(g => g.provManual),
    provCheck: cnt(g => g.prov?.status === "Check"), owls: cnt(g => g.hasOwls), provOverdue: cnt(g => g.provOverdue),
    owlsGroups: owls.size, credits: [...owls.values()].filter(g => g.outstanding < 0 && api.riskScore(g) >= 2).length }));
}
console.log(`\n${n} tests passed`);
