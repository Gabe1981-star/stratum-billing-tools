import fs from "node:fs";
import vm from "node:vm";

const [htmlPath, trackerPath, owlsPath, outputPath] = process.argv.slice(2);
const html = fs.readFileSync(htmlPath, "utf8");
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map((m) => m[1]);

const element = () => ({
  value: "",
  disabled: false,
  innerHTML: "",
  textContent: "",
  style: {},
  className: "",
  classList: { add() {}, remove() {} },
  addEventListener() {},
  click() {},
});

const elements = new Map();
const context = vm.createContext({
  console,
  setTimeout: (fn) => fn(),
  clearTimeout() {},
  Blob,
  URL,
  Date,
  Math,
  Intl,
  FileReader: class {},
  alert: (message) => { throw new Error(`Unexpected alert: ${message}`); },
  document: {
    body: { appendChild() {}, removeChild() {} },
    createElement: element,
    getElementById(id) {
      if (!elements.has(id)) elements.set(id, element());
      return elements.get(id);
    },
  },
});
context.window = context;
context.globalThis = context;

vm.runInContext(scripts[0], context, { filename: "sheetjs-embedded.js" });
vm.runInContext(`${scripts.at(-1)}\n;globalThis.__test={ST,parseTracker,parseOWLSxlsx,findSheet,readSheetStream,joinAndRender,actionsReport,overdueReport,criticalReport,provisionalsReleasedReport,finalsReleasedReport,owlsOnlyReport,gbsReport,sortedData,appendReport};`, context, { filename: "dashboard-app.js" });

const api = context.__test;
const trackerWorkbook = context.XLSX.read(fs.readFileSync(trackerPath), { type: "buffer", cellDates: true });
const finalSheetName = api.findSheet(trackerWorkbook, ["final billings tracker"]);
const finalRaw = context.XLSX.utils.sheet_to_json(trackerWorkbook.Sheets[finalSheetName], { header: 1, defval: "" });
const directFinalMap = api.readSheetStream(trackerWorkbook, finalSheetName, true);
const tracker = api.parseTracker(trackerWorkbook, trackerPath);
const syntheticWorkbook = context.XLSX.utils.book_new();
const syntheticSheet = context.XLSX.utils.aoa_to_sheet([
  finalRaw[0],
  ['PGTEST','Manual Test','','manager1','01st','','07th','','','Group Cash','Group','','Manual','Manual billing released'],
]);
context.XLSX.utils.book_append_sheet(syntheticWorkbook, syntheticSheet, 'Final Billings Tracker');
const syntheticManual = [...api.readSheetStream(syntheticWorkbook, 'Final Billings Tracker', true).values()][0];
const owls = api.parseOWLSxlsx(fs.readFileSync(owlsPath));
api.ST.tracker = tracker;
api.ST.owls = owls;
api.joinAndRender();

const trackerRows = [...tracker.values()];
const metrics = {
  groups: tracker.size,
  finalSheetName,
  directFinalRows: directFinalMap.size,
  directFinalReleased: [...directFinalMap.values()].filter((g) => g.sent).length,
  finalHeader: finalRaw[0],
  firstFinalRow: finalRaw[1],
  directFinalSamples: [...directFinalMap.values()].slice(0, 3),
  provisionalsReleased: trackerRows.filter((g) => g.provSent).length,
  finalsTotal: trackerRows.filter((g) => g.final).length,
  finalsReleased: trackerRows.filter((g) => g.finalSent).length,
  finalManualIncluded: trackerRows.filter((g) => g.final?.manual && g.finalSent).length,
  syntheticManualIncluded: syntheticManual.manual && syntheticManual.sent && syntheticManual.status === 'Manual',
  criticalProvisionals: trackerRows.filter((g) => g.criticalProvisional).length,
  owlsGroups: owls.size,
  owlsProductGroups: [...owls.values()].filter((g) => Object.values(g.products).some((p) => p.live || p.cancelled)).length,
};
metrics.finalSamples = trackerRows.filter((g) => g.final).slice(0, 5).map((g) => ({
  id: g.id, release: g.final.release, notes: g.final.notes, released: g.final.released,
  manual: g.final.manual, sent: g.final.sent, status: g.final.status,
}));

const reports = [
  api.actionsReport(),
  api.overdueReport(api.ST.exp_provOverdue, "prov", "Provisional Overdue", "Prov Date (col E)", "Provisional Overdue"),
  api.criticalReport(),
  api.provisionalsReleasedReport(),
  api.overdueReport(api.ST.exp_finalOverdue, "final", "Final Overdue", "Final Date (col G)", "Final Overdue"),
  api.finalsReleasedReport(),
  api.owlsOnlyReport(),
  api.gbsReport(api.sortedData(api.ST.gbsData), "Group Balance Summary (OWLS)", "Group Balance Summary"),
  api.gbsReport([...api.ST.gbsLiveData].sort((a, b) => b.outstanding - a.outstanding), "Group Balance Summary (Live Policies Only)", "GBS Live Only"),
];

for (const report of reports) {
  if (report.headers.at(-1) !== "Notes") throw new Error(`${report.sheetName} does not end with Notes`);
}

const workbook = context.XLSX.utils.book_new();
reports.forEach((report) => api.appendReport(workbook, report));
fs.writeFileSync(outputPath, context.XLSX.write(workbook, { type: "buffer", bookType: "xlsx", compression: true }));

console.log(JSON.stringify({ metrics, sheets: workbook.SheetNames, outputPath }, null, 2));
