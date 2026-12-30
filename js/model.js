/*
 * DSLB interactive model - engine wrapper.
 * Loads the project workbook (data/model.xlsx), recalculates it in memory with HyperFormula
 * and reads results from the workbook's own sheets. The workbook file is never modified.
 *
 * Copyright (C) 2026 Samad Sirohey. Licensed under the GNU GPL v3 (see LICENSE).
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.DSLBModel = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  // Control-sheet cells the reader may change. cell = A1 address on 'Control'.
  const PARAMS = [
    { id: "fLo",  cell: "B27", label: "Debt trigger, lower (% of 5-year average revenue)", group: "fiscal", min: 50,  max: 300, step: 5, v8only: true },
    { id: "fHi",  cell: "B28", label: "Debt trigger, upper", group: "fiscal", min: 50, max: 400, step: 5, v8only: true },
    { id: "fLoBps", cell: "B29", label: "Step-up at lower trigger (bps)", group: "fiscal", min: 0, max: 400, step: 5, v8only: true },
    { id: "fHiBps", cell: "B30", label: "Step-up at upper trigger (bps)", group: "fiscal", min: 0, max: 600, step: 5 },
    { id: "rewardLevel", cell: "B31", label: "Step-down when debt is below (% of revenue)", group: "fiscal", min: 0, max: 200, step: 5 },
    { id: "rewardBps", cell: "B32", label: "Step-down (bps)", group: "fiscal", min: 0, max: 200, step: 5 },
    { id: "eLo",  cell: "B33", label: "Rescue debt + guarantees trigger, lower (% of revenue)", group: "exposure", min: 0, max: 300, step: 5 },
    { id: "eHi",  cell: "B34", label: "Trigger, upper", group: "exposure", min: 0, max: 500, step: 5 },
    { id: "eLoBps", cell: "B35", label: "Step-up at lower trigger (bps)", group: "exposure", min: 0, max: 400, step: 5 },
    { id: "eHiBps", cell: "B36", label: "Step-up at upper trigger (bps)", group: "exposure", min: 0, max: 800, step: 5 },
    { id: "cLo",  cell: "B37", label: "Credit gap trigger, lower (percentage points)", group: "credit", min: 0, max: 40, step: 1, v8only: true },
    { id: "cHi",  cell: "B38", label: "Credit gap trigger, upper", group: "credit", min: 0, max: 60, step: 1, v8only: true },
    { id: "cLoBps", cell: "B39", label: "Step-up at lower trigger (bps)", group: "credit", min: 0, max: 400, step: 5, v8only: true },
    { id: "cHiBps", cell: "B40", label: "Step-up at upper trigger (bps)", group: "credit", min: 0, max: 600, step: 5, v8only: true },
    { id: "stepCap", cell: "B41", label: "Cap on total step-up (bps)", group: "caps", min: 0, max: 1500, step: 25 },
    { id: "costCap", cell: "B42", label: "Cap on yearly cost (% of revenue)", group: "caps", min: 0, max: 15, step: 0.5 },
    { id: "rewardOn", cell: "B59", label: "Trajectory reward on", group: "rules", type: "switch" },
    { id: "rewardFall", cell: "B60", label: "Fall in debt that earns the waiver (points over 3 years)", group: "rules", min: 0, max: 30, step: 1, v8only: true },
    { id: "rewardShare", cell: "B61", label: "Share of fiscal step-up waived (%)", group: "rules", min: 0, max: 100, step: 5, v8only: true },
    { id: "freezeOn", cell: "B62", label: "Contraction freeze on", group: "rules", type: "switch" },
    { id: "freezeAt", cell: "B63", label: "Freeze when nominal GDP growth is below (%)", group: "rules", min: -10, max: 5, step: 0.5 },
    { id: "fSlope", cell: "B72", label: "Fiscal step: bps per point of debt above the step-down level", group: "fiscal", min: 0, max: 10, step: 0.5, v9only: true },
    { id: "relief", cell: "B73", label: "Relief: bps removed per point of 3-year fall in debt", group: "fiscal", min: 0, max: 20, step: 0.5, v9only: true },
    { id: "eSlope", cell: "B78", label: "Exposure charge below the lower trigger (bps per point)", group: "exposure", min: 0, max: 5, step: 0.25, v9only: true },
    { id: "cFree", cell: "B74", label: "Credit gap: free points before any charge", group: "credit", min: 0, max: 20, step: 1, v9only: true },
    { id: "cSlopeIn", cell: "B75", label: "Credit charge inside the band (bps per point)", group: "credit", min: 0, max: 15, step: 0.5, v9only: true },
    { id: "cBand", cell: "B77", label: "Band width (points); the low-debt discount fades over it", group: "credit", min: 5, max: 40, step: 1, v9only: true },
    { id: "cSlopeOut", cell: "B76", label: "Credit charge above the band (bps per point)", group: "credit", min: 0, max: 15, step: 0.5, v9only: true },
    { id: "grid", cell: "B80", label: "Grid version", group: "grid", type: "hidden" },
  ];
  const COUNTRIES = [
    ["GR", "Greece"], ["IT", "Italy"], ["PT", "Portugal"], ["ES", "Spain"], ["CY", "Cyprus"],
    ["IE", "Ireland"], ["DE", "Germany"], ["BE", "Belgium"], ["FR", "France"], ["NL", "Netherlands"],
  ];
  const CRISIS = { GR: 2010, IE: 2010, IT: 2011, PT: 2011, ES: 2012, CY: 2012 };

  function a1(cell) { // "B27" -> {row:26,col:1}
    const m = /^([A-Z]+)(\d+)$/.exec(cell); let c = 0;
    for (const ch of m[1]) c = c * 26 + (ch.charCodeAt(0) - 64);
    return { row: parseInt(m[2], 10) - 1, col: c - 1 };
  }

  class Model {
    constructor(HyperFormula, XLSX) { this.HF = HyperFormula; this.XLSX = XLSX; this.hf = null; this.defaults = {}; }

    /** data: ArrayBuffer / Uint8Array / Buffer with the .xlsx bytes. */
    load(data) {
      const XLSX = this.XLSX;
      const wb = XLSX.read(data, { type: data instanceof ArrayBuffer ? "array" : "buffer", cellFormula: true, cellNF: false });
      const sheets = {};
      for (const name of wb.SheetNames) {
        const ws = wb.Sheets[name]; const ref = ws["!ref"];
        if (!ref) { sheets[name] = [[]]; continue; }
        const r = XLSX.utils.decode_range(ref); const arr = [];
        for (let R = 0; R <= r.e.r; R++) {
          const row = [];
          for (let C = 0; C <= r.e.c; C++) {
            const c = ws[XLSX.utils.encode_cell({ r: R, c: C })];
            if (!c) row.push(null);
            else if (c.f) row.push("=" + c.f);
            else row.push(c.v === undefined ? null : c.v);
          }
          arr.push(row);
        }
        sheets[name] = arr;
      }
      this.hf = this.HF.buildFromSheets(sheets, { licenseKey: "gpl-v3" });
      this.sid = (n) => this.hf.getSheetId(n);
      for (const p of PARAMS) this.defaults[p.id] = this.getControl(p.cell);
      this.cvDefaults = { threshold: this.cvGet("B4"), window: this.cvGet("B5") };
      this._pools = null;
      return this;
    }

    getControl(cell) { const { row, col } = a1(cell); return this.hf.getCellValue({ sheet: this.sid("Control"), row, col }); }
    setControl(cell, v) { const { row, col } = a1(cell); this.hf.setCellContents({ sheet: this.sid("Control"), row, col }, [[v]]); }
    cvGet(cell) { const { row, col } = a1(cell); return this.hf.getCellValue({ sheet: this.sid("Country View"), row, col }); }
    cvSet(cell, v) { const { row, col } = a1(cell); this.hf.setCellContents({ sheet: this.sid("Country View"), row, col }, [[v]]); }

    /** values: {paramId: number}; anything omitted keeps its current value. */
    setParams(values) {
      this.hf.batch(() => { for (const p of PARAMS) if (p.id in values) this.setControl(p.cell, Number(values[p.id])); });
    }
    resetParams() { this.setParams(this.defaults); this.cvSet("B4", this.cvDefaults.threshold); this.cvSet("B5", this.cvDefaults.window); }
    currentParams() { const o = {}; for (const p of PARAMS) o[p.id] = this.getControl(p.cell); return o; }

    pools() {
      if (this._pools) return this._pools;
      const sid = this.sid("Pools"); const dim = this.hf.getSheetDimensions(sid);
      const vals = this.hf.getRangeValues({ start: { sheet: sid, row: 4, col: 0 }, end: { sheet: sid, row: dim.height - 1, col: 14 } });
      const m = {};
      for (const r of vals) if (r[0]) m[r[0] + "|" + r[1]] = {
        revenue: r[2], interest: r[3], committed: r[4], squeezable: r[5],
        invest: r[12], subsidies: r[13], procurement: r[14],
      };
      return (this._pools = m);
    }

    /** Settings that are not Control cells: rolling window (1-4 years) and bite threshold. */
    setView({ window, threshold }) {
      if (window !== undefined) this.cvSet("B5", Number(window));
      if (threshold !== undefined) this.cvSet("B4", Number(threshold));
    }

    /** Results for one country, 1999-2013, read from the workbook's Country View and Pools sheets. */
    country(code) {
      this.cvSet("B3", code);
      const sid = this.sid("Country View");
      const v = this.hf.getRangeValues({ start: { sheet: sid, row: 10, col: 0 }, end: { sheet: sid, row: 24, col: 16 } });
      const pools = this.pools(); const rows = [];
      for (const r of v) {
        const year = r[0]; const p = pools[code + "|" + year] || {};
        const num = (x) => (typeof x === "number" ? x : null);
        const costPct = num(r[8]) || 0;
        const stepEur = p.revenue ? (costPct / 100) * p.revenue : null;
        rows.push({
          year, debtPctAvgRev: num(r[1]), exposurePctAvgRev: num(r[2]),
          fiscalBps: num(r[3]), exposureBps: num(r[4]), creditBps: num(r[5]), rawBps: num(r[6]), chargedBps: num(r[7]),
          costPctRev: num(r[8]), costNoRewardFreezePctRev: num(r[9]), interestPctRev: num(r[10]), poolPctRev: num(r[11]),
          annualShare: num(r[12]), windowCost: num(r[13]), windowShare: num(r[14]), bite: r[15] === 1, windowCumulativePool: num(r[16]),
          revenue: p.revenue ?? null, interest: p.interest ?? null, squeezable: p.squeezable ?? null,
          invest: p.invest ?? null, subsidies: p.subsidies ?? null, procurement: p.procurement ?? null,
          stepEur, interestWithStep: p.interest != null && stepEur != null ? p.interest + stepEur : null,
        });
      }
      return {
        code, rows, crisis: CRISIS[code] || null,
        summary: {
          peakAnnualShare: this.cvGet("M4"), shareIn2007: this.cvGet("M5"), windowShare2007: this.cvGet("M6"),
          peakWindowShare: this.cvGet("M7"), firstBiteYear: this.cvGet("M8"), peakWindowShareThrough2007: this.cvGet("M9"),
        },
      };
    }
  }
  return { Model, PARAMS, COUNTRIES, CRISIS };
});
