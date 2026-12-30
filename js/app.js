/* DSLB explorer - user interface. Copyright (C) 2026 Samad Sirohey. GNU GPL v3. */
(function () {
  "use strict";
  const { Model, PARAMS, COUNTRIES, CRISIS } = DSLBModel;
  const GROUPS = [
    { id: "fiscal", title: "Debt grid", text: "Charge more when debt is high against the government's five-year average revenue, and give a small discount when it is low." },
    { id: "exposure", title: "Bank exposure grid", text: "Charge more when rescue debt plus guarantees are large against revenue." },
    { id: "credit", title: "Credit-boom grid", text: "Charge more when private credit runs ahead of its trend (the BIS credit gap)." },
    { id: "caps", title: "Caps", text: "Ceilings that stop a push from becoming a punishment." },
    { id: "rules", title: "Rules", text: "The reward for falling debt and the pause in a contraction." },
  ];
  const TEXT9 = {
    fiscal: "Version 9: the charge climbs by a set number of bps for every point of debt above the step-down level (up to the upper step-up), and falling debt earns relief point by point instead of a single waiver.",
    exposure: "Version 9: the charge ramps up from zero instead of jumping at the lower trigger.",
    credit: "Version 9: the first few points are free, the charge then rises through a band, and it keeps rising above the band. The low-debt discount fades out as the gap grows.",
  };
  const COLORS = { invest: "#8fa8c8", subsidies: "#d3bf8a", procurement: "#a9c7a4", paid: "#333333", step: "#b22222" };
  const state = { countries: ["GR", "IT", "PT"], params: {}, window: 2, threshold: 25, same: true };
  let model = null, charts = [], timer = null;

  const $ = (s) => document.querySelector(s);
  const fmt = (x, d = 0) => (x == null || isNaN(x) ? "n/a" : x.toLocaleString("en-GB", { minimumFractionDigits: d, maximumFractionDigits: d }));
  const pct = (x, d = 0) => (x == null || isNaN(x) ? "n/a" : fmt(x * 100, d) + "%");

  /* ---------- start-up ---------- */
  async function start() {
    try {
      let buf;
      if (window.EMBEDDED_MODEL_B64) {
        const bin = atob(window.EMBEDDED_MODEL_B64); const u = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); buf = u.buffer;
      } else {
        const r = await fetch("data/model.xlsx"); if (!r.ok) throw new Error("Could not load data/model.xlsx (" + r.status + ")");
        buf = await r.arrayBuffer();
      }
      model = new Model(HyperFormula, XLSX).load(buf);
    } catch (e) {
      const s = $("#status"); s.className = "status err";
      s.textContent = "The workbook could not be loaded: " + e.message + ". If you opened this file directly from your computer, serve the folder with a local web server (see README) or use the standalone file.";
      return;
    }
    state.params = Object.assign({}, model.defaults);
    state.window = model.cvDefaults.window || 2; state.threshold = Math.round((model.cvDefaults.threshold || 0.25) * 100);
    readHash(); buildControls(); buildChips();
    $("#status").style.display = "none"; $("#viewbar").style.display = ""; $("#foot").style.display = "";
    render();
  }

  /* ---------- controls ---------- */
  function buildChips() {
    const box = $("#chips"); box.innerHTML = "";
    for (const [code, name] of COUNTRIES) {
      const l = document.createElement("label"); l.className = "chip" + (state.countries.includes(code) ? " on" : "");
      l.innerHTML = '<input type="checkbox"> ' + name; const cb = l.querySelector("input"); cb.checked = state.countries.includes(code);
      cb.addEventListener("change", () => {
        state.countries = COUNTRIES.map((c) => c[0]).filter((c) => (c === code ? cb.checked : state.countries.includes(c)));
        l.classList.toggle("on", cb.checked); schedule();
      });
      box.appendChild(l);
    }
  }
  function field(p) {
    const wrap = document.createElement("div");
    if (p.type === "switch") {
      wrap.className = "switch"; wrap.dataset.id = p.id;
      wrap.innerHTML = '<input type="checkbox" id="p_' + p.id + '"><label for="p_' + p.id + '">' + p.label + "</label>";
      const cb = wrap.querySelector("input"); cb.checked = state.params[p.id] === 1;
      cb.addEventListener("change", () => { state.params[p.id] = cb.checked ? 1 : 0; schedule(); });
      return wrap;
    }
    wrap.className = "param"; wrap.dataset.id = p.id;
    wrap.innerHTML = '<label for="p_' + p.id + '">' + p.label + '</label><input type="number" id="p_' + p.id + '" min="' + p.min + '" max="' + p.max + '" step="' + p.step + '"><input type="range" min="' + p.min + '" max="' + p.max + '" step="' + p.step + '">';
    const num = wrap.querySelector('input[type=number]'), rng = wrap.querySelector("input[type=range]");
    num.value = state.params[p.id]; rng.value = state.params[p.id];
    const set = (v) => { if (v === "" || isNaN(Number(v))) return; state.params[p.id] = Number(v); num.value = v; rng.value = v; schedule(); };
    num.addEventListener("input", () => set(num.value)); rng.addEventListener("input", () => set(rng.value));
    return wrap;
  }
  const vis = (p) => p.type !== "hidden" && !(p.v8only && state.params.grid === 9) && !(p.v9only && state.params.grid !== 9);
  function buildControls() {
    const box = $("#controls"); box.innerHTML = "";
    const gv = document.createElement("div"); gv.className = "gridpick";
    gv.innerHTML = '<div class="gp-title">Which grid?</div>' +
      '<label><input type="radio" name="gridv" value="8"> <b>v8, the paper\'s grid</b></label>' +
      '<label><input type="radio" name="gridv" value="9"> <b>v9, the revised grid</b></label>' +
      '<p class="hint">v9 is the version after the incentive test (post 5): smooth slopes instead of cliffs, and a charge that keeps rising above the old credit ceiling. Its slopes were chosen after seeing the crisis, so treat it as a design fix, not a forecast.</p>';
    for (const r of gv.querySelectorAll("input")) { r.checked = Number(r.value) === (state.params.grid || 8); r.addEventListener("change", () => { state.params.grid = Number(r.value); buildControls(); schedule(); }); }
    box.appendChild(gv);
    for (const g of GROUPS) {
      const d = document.createElement("details"); d.open = g.id === "fiscal" || g.id === "caps";
      d.innerHTML = "<summary>" + g.title + '</summary><p class="hint">' + g.text + (state.params.grid === 9 && TEXT9[g.id] ? " " + TEXT9[g.id] : "") + "</p>";
      for (const p of PARAMS.filter((q) => q.group === g.id && vis(q))) d.appendChild(field(p));
      box.appendChild(d);
    }
    const v = document.createElement("details"); v.open = true;
    v.innerHTML = '<summary>How hard does it push?</summary><p class="hint">The share of the squeezable pool used by the step-up, averaged over a rolling window. A short window means a government cannot borrow early and leave the bill to its successor.</p>' +
      '<div class="param"><label for="w">Window (years, 1 to 4)</label><input type="number" id="w" min="1" max="4" step="1"></div>' +
      '<div class="param"><label for="t">Severe if the step-up uses this share of the pool (%)</label><input type="number" id="t" min="5" max="100" step="5"></div>';
    box.appendChild(v);
    v.querySelector("#w").value = state.window; v.querySelector("#t").value = state.threshold;
    v.querySelector("#w").addEventListener("input", (e) => { const x = Number(e.target.value); if (x >= 1 && x <= 4) { state.window = x; schedule(); } });
    v.querySelector("#t").addEventListener("input", (e) => { const x = Number(e.target.value); if (x > 0 && x <= 100) { state.threshold = x; schedule(); } });
  }
  function syncControls() {
    for (const p of PARAMS) {
      const w = document.querySelector('[data-id="' + p.id + '"]'); if (!w) continue;
      const changed = state.params[p.id] !== model.defaults[p.id];
      if (p.type === "switch") w.querySelector("input").checked = state.params[p.id] === 1;
      else { w.querySelector("input[type=number]").value = state.params[p.id]; w.querySelector("input[type=range]").value = state.params[p.id]; w.classList.toggle("changed", changed); }
    }
    $("#w").value = state.window; $("#t").value = state.threshold;
    const n = changedList().length;
    $("#changedNote").innerHTML = n ? '<span class="diff">' + n + " setting" + (n > 1 ? "s differ" : " differs") + "</span> from the paper (shown in red)." : "These are the paper's settings.";
  }
  function changedList() {
    const out = PARAMS.filter((p) => state.params[p.id] !== model.defaults[p.id]).map((p) => p.id);
    if (state.window !== model.cvDefaults.window) out.push("window");
    if (state.threshold !== Math.round(model.cvDefaults.threshold * 100)) out.push("threshold");
    return out;
  }

  /* ---------- state in the link ---------- */
  function writeHash() {
    const p = PARAMS.filter((q) => state.params[q.id] !== model.defaults[q.id]).map((q) => q.id + ":" + state.params[q.id]).join(",");
    const h = new URLSearchParams(); h.set("c", state.countries.join(",")); h.set("w", state.window); h.set("t", state.threshold); if (p) h.set("p", p);
    history.replaceState(null, "", "#" + h.toString());
  }
  function readHash() {
    if (!location.hash.length) return;
    const h = new URLSearchParams(location.hash.slice(1));
    if (h.get("c")) state.countries = h.get("c").split(",").filter((c) => COUNTRIES.some((x) => x[0] === c));
    if (h.get("w") && h.get("w") >= 1 && h.get("w") <= 4) state.window = Number(h.get("w"));
    if (h.get("t")) state.threshold = Number(h.get("t"));
    if (h.get("p")) for (const kv of h.get("p").split(",")) { const [k, v] = kv.split(":"); if (k in model.defaults && !isNaN(Number(v))) state.params[k] = Number(v); }
  }

  /* ---------- rendering ---------- */
  function schedule() { clearTimeout(timer); timer = setTimeout(render, 120); }
  const crisisPlugin = {
    id: "crisis",
    afterDraw(chart) {
      const y = chart.options.plugins.crisisYear; if (!y) return; const x = chart.scales.x.getPixelForValue(String(y)); if (isNaN(x)) return;
      const c = chart.ctx; c.save(); c.setLineDash([6, 3, 1, 3]); c.strokeStyle = "#444"; c.lineWidth = 1;
      c.beginPath(); c.moveTo(x, chart.chartArea.top); c.lineTo(x, chart.chartArea.bottom); c.stroke(); c.restore();
    },
  };
  Chart.register(crisisPlugin);
  const base = (extra) => Object.assign({ responsive: true, maintainAspectRatio: false, animation: false, interaction: { mode: "index", intersect: false },
    plugins: { legend: { position: "bottom", labels: { boxWidth: 12, font: { size: 11 } } }, tooltip: { itemSort: (a, b) => b.datasetIndex - a.datasetIndex } } }, extra || {});
  function ds(label, data, color, extra) { return Object.assign({ label, data, borderColor: color, backgroundColor: color, borderWidth: 2, pointRadius: 0, tension: 0.15 }, extra || {}); }

  function render() {
    if (!model) return;
    for (const c of charts) c.destroy(); charts = [];
    state.same = $("#sameScale").checked;
    model.resetParams(); model.setParams(state.params); model.setView({ window: state.window, threshold: state.threshold / 100 });
    const data = state.countries.map((c) => model.country(c));
    syncControls(); writeHash();
    const cards = $("#cards"); cards.innerHTML = "";
    cards.style.gridTemplateColumns = "repeat(" + (data.length >= 3 ? 3 : Math.max(1, data.length)) + ", minmax(0, 1fr))";
    if (window.innerWidth < 1250 && data.length >= 3) cards.style.gridTemplateColumns = "repeat(2, minmax(0, 1fr))";
    if (window.innerWidth < 900) cards.style.gridTemplateColumns = "1fr";
    if (!data.length) { cards.innerHTML = '<div class="card">Pick at least one country on the left.</div>'; return; }
    const maxPct = Math.max(100, ...data.flatMap((d) => d.rows.map((r) => (r.interestWithStep / r.squeezable) * 100)).filter(isFinite));
    const maxShare = Math.max(60, ...data.flatMap((d) => d.rows.map((r) => (r.annualShare || 0) * 100)));
    for (const d of data) {
      const name = COUNTRIES.find((c) => c[0] === d.code)[1]; const yrs = d.rows.map((r) => String(r.year));
      const card = document.createElement("div"); card.className = "card";
      const r07 = d.rows.find((r) => r.year === 2007);
      card.innerHTML = "<h3>" + name + '</h3><p class="sub">' + (d.crisis ? "Crisis year " + d.crisis : "Control: no crisis") + " &middot; grid " + (state.params.grid === 9 ? "v9 (revised)" : "v8 (paper)") + "</p>" +
        "<h4>The money: what could be cut, and what interest takes (EUR bn)</h4><div class=\"chartbox\"><canvas></canvas></div>" +
        "<h4>Interest as a share of the squeezable pool</h4><div class=\"chartbox\"><canvas></canvas></div>" +
        "<h4>How hard the step-up pushes (share of pool used)</h4><div class=\"chartbox\"><canvas></canvas></div>" +
        '<table class="kv">' +
        "<tr><td>2007 step-up charged</td><td>" + fmt(r07.chargedBps) + " bps (" + fmt(r07.costPctRev, 1) + "% of revenue)</td></tr>" +
        "<tr><td>2007 step-up as share of the pool</td><td>" + pct(r07.annualShare, 1) + "</td></tr>" +
        "<tr><td>Highest " + state.window + "-year average before 2008</td><td>" + pct(d.summary.peakWindowShareThrough2007, 1) + "</td></tr>" +
        "<tr><td>First year the average reaches " + state.threshold + "%</td><td>" + d.summary.firstBiteYear + "</td></tr>" +
        "<tr><td>Highest " + state.window + "-year average, any year</td><td>" + pct(d.summary.peakWindowShare, 1) + "</td></tr></table>";
      cards.appendChild(card);
      const cv = card.querySelectorAll("canvas"); const cy = d.crisis;
      const eur = (k) => d.rows.map((r) => (r[k] == null ? null : r[k] / 1000));
      charts.push(new Chart(cv[0], { data: { labels: yrs, datasets: [
        ds("Public investment", eur("invest"), COLORS.invest, { type: "bar", stack: "pool", order: 5, borderWidth: 0 }),
        ds("Subsidies", eur("subsidies"), COLORS.subsidies, { type: "bar", stack: "pool", order: 5, borderWidth: 0 }),
        ds("Procurement", eur("procurement"), COLORS.procurement, { type: "bar", stack: "pool", order: 5, borderWidth: 0 }),
        ds("Interest paid", eur("interest"), COLORS.paid, { type: "line", stack: "l1", order: 1 }),
        ds("Interest with the step-up", eur("interestWithStep"), COLORS.step, { type: "line", stack: "l2", order: 0 }),
      ] }, options: base({ scales: { x: { stacked: true, ticks: { font: { size: 10 } } }, y: { stacked: true, beginAtZero: true, ticks: { font: { size: 10 } } } }, plugins: Object.assign({}, base().plugins, { crisisYear: cy }) }) }));
      const ip = d.rows.map((r) => (r.interest / r.squeezable) * 100), tp = d.rows.map((r) => (r.interestWithStep / r.squeezable) * 100);
      charts.push(new Chart(cv[1], { type: "line", data: { labels: yrs, datasets: [
        ds("Interest paid", ip, COLORS.paid), ds("Interest with the step-up", tp, COLORS.step, { fill: "-1", backgroundColor: "rgba(178,34,34,.15)" }),
        ds("100% = interest takes the whole pool", yrs.map(() => 100), "#888", { borderDash: [3, 3], borderWidth: 1 }),
      ] }, options: base({ scales: { x: { ticks: { font: { size: 10 } } }, y: { beginAtZero: true, max: state.same ? Math.ceil(maxPct / 20) * 20 : undefined, ticks: { callback: (v) => v + "%", font: { size: 10 } } } }, plugins: Object.assign({}, base().plugins, { crisisYear: cy }) }) }));
      charts.push(new Chart(cv[2], { data: { labels: yrs, datasets: [
        ds("Step-up that year", d.rows.map((r) => (r.annualShare == null ? null : r.annualShare * 100)), "#e7c4c4", { type: "bar", order: 3, borderWidth: 0 }),
        ds(state.window + "-year average", d.rows.map((r) => (r.windowShare == null ? null : r.windowShare * 100)), COLORS.step, { type: "line", order: 0, borderWidth: 2.5 }),
        ds("Severe (" + state.threshold + "%)", yrs.map(() => state.threshold), "#444", { type: "line", order: 1, borderDash: [5, 3], borderWidth: 1 }),
        ds("Extreme (50%)", yrs.map(() => 50), "#444", { type: "line", order: 2, borderDash: [1, 3], borderWidth: 1 }),
      ] }, options: base({ scales: { x: { ticks: { font: { size: 10 } } }, y: { beginAtZero: true, max: state.same ? Math.ceil(Math.max(maxShare, 60) / 10) * 10 : undefined, ticks: { callback: (v) => v + "%", font: { size: 10 } } } }, plugins: Object.assign({}, base().plugins, { crisisYear: cy }) }) }));
    }
  }

  /* ---------- buttons ---------- */
  $("#reset").addEventListener("click", () => { state.params = Object.assign({}, model.defaults); state.window = model.cvDefaults.window; state.threshold = Math.round(model.cvDefaults.threshold * 100); render(); });
  $("#sameScale").addEventListener("change", schedule);
  $("#link").addEventListener("click", () => { writeHash(); (navigator.clipboard ? navigator.clipboard.writeText(location.href) : Promise.reject()).then(() => alert("Link copied."), () => prompt("Copy this link:", location.href)); });
  $("#download").addEventListener("click", () => {
    const wb = XLSX.utils.book_new();
    const set = [["Setting", "Paper value", "Your value"]].concat(PARAMS.map((p) => [p.label + " [" + p.group + "]", model.defaults[p.id], state.params[p.id]]));
    set.push(["Rolling window (years)", model.cvDefaults.window, state.window], ["Severe threshold (% of pool)", Math.round(model.cvDefaults.threshold * 100), state.threshold]);
    set.push([], ["Temporary results file made in the browser from data/model.xlsx. The workbook itself is not changed."]);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(set), "Settings");
    model.resetParams(); model.setParams(state.params); model.setView({ window: state.window, threshold: state.threshold / 100 });
    const head = ["Year", "Debt % avg revenue", "Exposure % avg revenue", "Fiscal step (bps)", "Exposure step (bps)", "Credit step (bps)", "Raw total (bps)", "Charged (bps, after caps and freeze)", "Step-up cost % revenue", "Interest % revenue", "Squeezable pool % revenue", "Step-up share of pool", "Window cost % revenue", "Window average share of pool", "Bite (1 = at or above threshold)", "Revenue EUR m", "Interest EUR m", "Public investment EUR m", "Subsidies EUR m", "Procurement EUR m", "Squeezable pool EUR m", "Step-up cost EUR m", "Interest with step-up EUR m"];
    for (const code of state.countries) {
      const d = model.country(code);
      const rows = d.rows.map((r) => [r.year, r.debtPctAvgRev, r.exposurePctAvgRev, r.fiscalBps, r.exposureBps, r.creditBps, r.rawBps, r.chargedBps, r.costPctRev, r.interestPctRev, r.poolPctRev, r.annualShare, r.windowCost, r.windowShare, r.bite ? 1 : 0, r.revenue, r.interest, r.invest, r.subsidies, r.procurement, r.squeezable, r.stepEur, r.interestWithStep]);
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([head].concat(rows)), code);
    }
    XLSX.writeFile(wb, "dslb-explorer-results.xlsx");
  });
  window.addEventListener("resize", () => { clearTimeout(timer); timer = setTimeout(render, 250); });
  start();
})();
