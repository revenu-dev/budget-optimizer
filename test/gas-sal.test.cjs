/* SAL + cpSAL (7 Dec 2026): Doss's header order, where "sal" sits inside "cpsal". `node test/gas-sal.test.cjs`. */
const fs = require("fs"), vm = require("vm");
const src = fs.readFileSync(process.argv[2] || require("path").join(__dirname, "..", "gas.js"), "utf8");
function makeSheet(hdrs) {
  const W = hdrs.length;
  const rows = [hdrs.slice()];
  const mk = (g, c) => { const r = Array(W).fill(""); r[hdrs.indexOf("Budget Group")] = g; r[hdrs.indexOf("Campaign")] = c; return r; };
  rows.push(mk("G1", "A"), mk("", "B"));
  const sheet = {
    getName: () => "Pacing & Optimization", getLastRow: () => rows.length, getLastColumn: () => W,
    getRange: (r, c, nr, nc) => ({
      getValues: () => rows.slice(r - 1, r - 1 + nr).map((x) => x.slice(c - 1, c - 1 + nc)),
      setValues: (v) => { v.forEach((row, i) => row.forEach((x, j) => { rows[r - 1 + i][c - 1 + j] = x; })); },
    }),
  };
  return { sheet, rows };
}
function run(hdrs, payload) {
  const t = makeSheet(hdrs);
  const ctx = {
    SpreadsheetApp: { openById: () => ({ getSheetByName: () => t.sheet, getSheets: () => [t.sheet] }) },
    ContentService: { createTextOutput: (s) => ({ s, setMimeType() { return this; } }), MimeType: { JSON: 1 } },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    console,
  };
  vm.createContext(ctx); vm.runInContext(src, ctx);
  const out = ctx.doPost({ postData: { contents: JSON.stringify(payload) } });
  return { res: JSON.parse(out.s), rows: t.rows, col: (h) => hdrs.indexOf(h) };
}
let pass = 0, fail = 0; const ok = (n, c, x) => { c ? pass++ : fail++; console.log((c ? "  ok   " : "  FAIL ") + n + (c ? "" : " -> " + JSON.stringify(x))); };
const base = { action: "write", sheetId: "1234567890abcdefghijklmnop", tabName: "Pacing & Optimization" };
const DOSS = ["Channel", "Budget Group", "Campaign", "Cost", "Clicks", "CPC", "Leads", "CPL", "SAL", "cpSAL", "Lost IS (Budget)", "Engine", "Percentage\nWeighting\nActual", "Percentage\nWeighting\nSuggested"];
const results = [{ budgetGroup: "G1", campaign: "A", rowIndex: 2, cost: 100, sal: 4, cpSal: 25, lostIsBudget: 12.5, suggestedWeighting: 60 }, { budgetGroup: "G1", campaign: "B", rowIndex: 3, cost: 50, suggestedWeighting: 40 }];
const a = run(DOSS, Object.assign({}, base, { results }));
ok("success", a.res.success && a.res.rowsWritten === 2, a.res);
ok("SAL lands in SAL", a.rows[1][a.col("SAL")] === 4, a.rows[1]);
ok("cpSAL lands in cpSAL, not SAL", a.rows[1][a.col("cpSAL")] === 25, a.rows[1]);
ok("Lost IS still lands beside them", a.rows[1][a.col("Lost IS (Budget)")] === 12.5, a.rows[1]);
ok("a row sent without SAL keeps its cells", a.rows[2][a.col("SAL")] === "" && a.rows[2][a.col("cpSAL")] === "", a.rows[2]);
ok("columns names both", a.res.columns.indexOf("sal") >= 0 && a.res.columns.indexOf("cpSal") >= 0, a.res.columns);
// cpSAL before SAL in the sheet, and the long names.
const b = run(["Budget Group", "Campaign", "Cost per SAL", "No. SAL", "Sales Notes", "Percentage Weighting Suggested"], Object.assign({}, base, { results }));
ok("'Cost per SAL' is cpSAL and 'No. SAL' is SAL", b.rows[1][2] === 25 && b.rows[1][3] === 4, b.rows[1]);
ok("'Sales Notes' is never touched", b.rows[1][4] === "", b.rows[1]);
// A planner with no SAL columns: nothing else moves.
const c = run(["Budget Group", "Campaign", "Cost", "Percentage Weighting Suggested"], Object.assign({}, base, { results }));
ok("no SAL columns: still writes the rest", c.res.success && c.rows[1][2] === 100 && c.rows[1][3] === 0.6 && c.res.columns.indexOf("sal") < 0, c);
console.log(pass + " passed, " + fail + " failed"); process.exit(fail ? 1 : 0);
