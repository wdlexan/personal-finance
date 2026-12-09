/* Whole life estate model: Equitable Life Equimax Estate Builder #300387553, owned by the corporation.
 * Pure functions, no DOM. Loaded by index.html (global WholeLifeEstateModel) and by Node (module.exports). */
(function (root, factory) {
  const api = factory();
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  if (root) root.WholeLifeEstateModel = api;
})(typeof window !== "undefined" ? window : typeof globalThis !== "undefined" ? globalThis : null, function () {
  // Nov 26, 2026 baseline and 2026 BC terminal rates.
  const DEFAULTS = {
    policyNumber: "300387553",
    base: 29999.99, edo: 20000, edoStopAge: 65, offsetAge: 65,        // $49,999.99/yr total until the stop age
    csv0: 243177.23, db0: 2214530, acb0: 341437,
    gPay: 0.0575, gPost: 0.0425, dbSpread: 0.022, haircut: 0,       // CSV growth while paying / after offset; DB grows dbSpread slower
    topRate: 0.535, cgInclusion: 0.5, nonEligDividendRate: 0.4889,
  };
  DEFAULTS.cgRate = DEFAULTS.topRate * DEFAULTS.cgInclusion;         // 26.75%
  const NCPI_BASE = 0.004, NCPI_STEP = 0.09, NCPI_AGE0 = 56;         // net cost of pure insurance: 0.4% of net amount at risk at 56, rising 9% a year

  const contractPremium = (o, age) => o.base + (age < o.edoStopAge ? o.edo : 0);
  const isPaying = (o, age) => !(o.offsetAge > 0 && age >= o.offsetAge);
  const ncpi = (age, netAmountAtRisk) => Math.max(0, netAmountAtRisk) * NCPI_BASE * Math.exp(NCPI_STEP * (age - NCPI_AGE0));

  // One row per policy year (end-of-year values). prem = out-of-pocket corporate premium ($0 from the stop / offset age, when dividends fund it).
  // cdaCredit = Math.max(0, Death Benefit - ACB), the tax-free capital dividend credit at death.
  function buildWholeLifeEstateSchedule(opts) {
    const o = Object.assign({}, DEFAULTS, opts), n = o.years || 40, startAge = o.curAge ?? 56, startYear = o.startYear ?? 2026;
    const rows = []; let csv = o.csv0, db = o.db0, acb = o.acb0;
    for (let i = 0; i < n; i++) {
      const age = startAge + i, paying = isPaying(o, age), prem = paying ? contractPremium(o, age) : 0;
      const g = (paying ? o.gPay : o.gPost) - o.haircut;
      const cost = ncpi(age, db - csv);
      const nCsv = csv * (1 + g), nDb = Math.max(nCsv, db * (1 + g - o.dbSpread)), nAcb = Math.max(0, acb + prem - cost);
      csv = nCsv; db = nDb; acb = nAcb;
      rows.push({ i, age, year: startYear + i, prem, ncpi: cost, csv, db, acb, cdaCredit: Math.max(0, db - acb) });
    }
    return rows;
  }

  // Compare two projection runs (same strategy, policy included vs. excluded). Rows need { et, estate }.
  function compareEstateTax(withRows, noRows) {
    return withRows.map((r, i) => {
      const n = noRows[i] || r;
      return { etNoWl: n.et, etWl: r.et, etSaved: n.et - r.et, estateNoWl: n.estate, estateWl: r.estate, estateGain: r.estate - n.estate };
    });
  }

  // CSV text for a schedule. columns: [{ label, value: row => number|string }]. Defaults to the policy columns.
  const DEFAULT_COLUMNS = [
    { label: "Age", value: r => r.age }, { label: "Year", value: r => r.year },
    { label: "WL Prem", value: r => r.prem }, { label: "WL CSV", value: r => r.csv }, { label: "WL Death Benefit", value: r => r.db },
    { label: "WL ACB", value: r => r.acb }, { label: "WL Estate (CDA)", value: r => r.cdaCredit },
  ];
  function toScheduleCsv(rows, columns) {
    const cols = columns || DEFAULT_COLUMNS;
    const q = v => { const s = typeof v === "number" ? (Number.isFinite(v) ? String(Math.round(v * 100) / 100) : "") : String(v ?? ""); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
    return [cols.map(c => q(c.label)).join(",")].concat(rows.map(r => cols.map(c => q(c.value(r))).join(","))).join("\r\n");
  }
  return { DEFAULTS, buildWholeLifeEstateSchedule, compareEstateTax, toScheduleCsv, ncpi, contractPremium, isPaying };
});
