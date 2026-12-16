/* UI for the seasonality tool: file loading, settings, grids, chart and export. */
(function () {
  "use strict";
  const S = window.Seasonality;
  const $ = (id) => document.getElementById(id);
  const MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  const VIRIDIS = ["#440154","#481467","#482576","#453781","#3F4788","#39558C","#32648E","#2D718E","#287D8E","#238A8D",
                   "#1F968B","#20A386","#29AF7F","#3CBC75","#56C667","#75D054","#95D840","#BADE28","#DDE318","#FDE725"];
  let rawSeries = null, last = null, fileName = "";

  // ---------- loading
  function readFile(file) {
    fileName = file.name;
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        // CSV: keep dates as text so 05/10/2026 is read day-first (5 Oct), not US-style.
        const isCsv = /\.csv$/i.test(file.name);
        const wb = isCsv
          ? XLSX.read(new TextDecoder().decode(e.target.result), { type: "string", raw: true })
          : XLSX.read(new Uint8Array(e.target.result), { type: "array", cellDates: true });
        loadWorkbook(wb);
      } catch (err) { fail("Could not read that file: " + err.message); }
    };
    reader.readAsArrayBuffer(file);
  }
  // Every series in every sheet: Date/Price columns, or side-by-side [date, value] pairs.
  let allSeries = [];
  function loadWorkbook(wb) {
    allSeries = [];
    wb.SheetNames.forEach((name) => {
      const aoa = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null });
      S.parseSeries(aoa).forEach((s) => allSeries.push({
        name: wb.SheetNames.length > 1 && s.name.startsWith("Series") ? `${name} – ${s.name}` : s.name, rows: s.rows }));
    });
    if (!allSeries.length) return fail("No dates with prices were found. The sheet needs a date column with a number column right next to it.");
    const sel = $("series");
    sel.innerHTML = allSeries.map((s, i) => `<option value="${i}">${escapeHtml(s.name)} (${s.rows.length.toLocaleString()} rows)</option>`).join("");
    $("serieswrap").hidden = allSeries.length < 2;
    pick(0);
  }
  function pick(i) {
    const s = allSeries[i];
    $("ticker").value = s.name === "Series" ? fileName.replace(/\.(xlsx|xls|csv)$/i, "") : s.name;
    load(s.rows);
  }
  function load(series) {
    if (!series.length) return fail("No rows with a date and a price were found.");
    rawSeries = series;
    $("fileinfo").textContent = allSeries.length > 1
      ? `${fileName}: ${allSeries.length} series found, pick one above`
      : `${fileName}: ${series.length.toLocaleString()} rows loaded`;
    run();
  }
  function escapeHtml(t) { return String(t).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])); }
  function fail(msg) { $("fileinfo").innerHTML = `<span class="err">${msg}</span>`; }

  // ---------- settings
  function settings() {
    const years = $("exclude").value.split(/[^0-9]+/).filter((s) => s.length === 4).map(Number);
    return {
      weight: Number($("weight").value), trendOn: $("trend").checked, excludeYears: years,
      stdWindow: Math.max(2, Number($("stdw").value) || 22), trendWindow: Math.max(2, Number($("trendw").value) || 61),
    };
  }

  function run() {
    if (!rawSeries) return;
    const opts = settings();
    const start = $("start").value ? new Date($("start").value + "T00:00:00") : null;
    const series = start ? rawSeries.filter((r) => r.date >= start) : rawSeries;
    const table = S.buildTable(series, opts);
    if (table.rows.length < opts.trendWindow + 2) {
      $("results").hidden = true; $("empty").hidden = false; $("export").disabled = true;
      return fail(start ? "Not enough data after the start date. Clear the start date to use all of it." : "Not enough rows for the chosen windows.");
    }
    const grids = S.buildGrids(table);
    const seasonal = S.buildSeasonal(table, new Date());
    last = { table, grids, seasonal, opts };
    $("empty").hidden = true; $("results").hidden = false; $("export").disabled = false;
    renderStats(table, opts);
    renderGrids(grids);
    renderChart(seasonal);
    renderData(table);
  }

  // ---------- stats strip
  function renderStats(t, o) {
    const r = t.rows, fmt = (d) => d.toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" });
    const usedTo = r[t.lastIndex].date;
    const items = [
      ["Instrument", escapeHtml($("ticker").value || "-")],
      ["Data", `${fmt(r[r.length - 1].date)} → ${fmt(r[0].date)}`],
      ["Rows", r.length.toLocaleString()],
      ["Used in grids", `back to ${fmt(usedTo)}`],
      ["Excluded years", o.excludeYears.length ? o.excludeYears.join(", ") : "none"],
      ["Weight · Trend", `${o.weight} · ${o.trendOn ? "on" : "off"}`],
    ];
    $("stats").innerHTML = items.map(([k, v]) => `<div class="stat"><span>${k}</span><strong>${v}</strong></div>`).join("");
  }

  // ---------- heat-map tables (same colour rules as the Excel conditional formatting)
  const hex = (h) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16));
  const mix = (a, b, t) => a.map((x, i) => Math.round(x + (b[i] - x) * t));
  const BLUE = hex("#6A8FC7"), WHITE = hex("#FFFFFF"), RED = hex("#E8716B");
  const GREEN = hex("#63BE7B"), YELLOW = hex("#FFEB84");
  function scaler(values, low, mid, high) {
    const v = values.filter((x) => typeof x === "number" && isFinite(x)).sort((a, b) => a - b);
    if (!v.length) return () => "";
    const min = v[0], max = v[v.length - 1], med = v[Math.floor((v.length - 1) / 2)];
    return (x) => {
      if (typeof x !== "number" || !isFinite(x)) return "";
      let c;
      if (x <= med) c = mix(low, mid, med === min ? 1 : (x - min) / (med - min));
      else c = mix(mid, high, max === med ? 1 : (x - med) / (max - med));
      return `background:rgb(${c.join(",")})`;
    };
  }
  function table(grid, o) {
    o = Object.assign({ colors: true, low: BLUE, high: RED, digits: 2, total: null, rowAvg: null }, o);
    const color = o.colors ? scaler(grid.flat(), o.low, WHITE, o.high) : () => "";
    const tcolor = o.total ? scaler(o.total, GREEN, YELLOW, RED) : null;
    const f = (x) => (typeof x === "number" && isFinite(x) ? x.toFixed(o.digits) : "");
    let h = `<table class="hm"><thead><tr><th></th>${MONTHS.map((m) => `<th>${m}</th>`).join("")}${o.rowAvg ? "<th>Avg</th>" : ""}</tr></thead><tbody>`;
    grid.forEach((row, d) => {
      h += `<tr><th>${d + 1}</th>${row.map((x) => `<td style="${color(x)}">${f(x)}</td>`).join("")}`;
      if (o.rowAvg) h += `<td class="avg">${f(o.rowAvg[d])}</td>`;
      h += "</tr>";
    });
    if (o.total) {
      h += `<tr class="total"><th>Total</th>${o.total.map((x) => `<td style="${tcolor(x)}">${f(x)}</td>`).join("")}`;
      if (o.rowAvg) h += `<td class="avg">${f(o.total.reduce((s, x) => s + x, 0) / 12)}</td>`;
      h += "</tr>";
    }
    return h + "</tbody></table>";
  }
  function renderGrids(g) {
    $("g-yearly").innerHTML = table(g.yearly, { total: g.yearlyTotal });
    $("g-monthly").innerHTML = table(g.monthly, { total: g.monthlyTotal, rowAvg: g.monthlyRowAvg, low: RED, high: BLUE });
    $("g-avgscaled").innerHTML = table(g.avgScaled);
    $("g-zscaled").innerHTML = table(g.zScaled);
    $("g-zscaledstd").innerHTML = table(g.zScaledSTD);
    $("g-avgz").innerHTML = table(g.avgZ, { colors: false });
    $("g-avgstd").innerHTML = table(g.avgSTD, { colors: false });
    $("g-avgdet").innerHTML = table(g.avgDetrend, { colors: false });
    $("g-count").innerHTML = table(g.count, { colors: false, digits: 0 });
  }

  // ---------- seasonal chart
  function renderChart(s) {
    const x = Array.from({ length: 366 }, (_, i) => new Date(2024, 0, 1 + i)); // leap-year axis
    const traces = [];
    const n = s.lines.length;
    s.lines.forEach((l, i) => {
      const col = VIRIDIS[Math.round((i / Math.max(1, n - 1)) * (VIRIDIS.length - 1))];
      traces.push({ x, y: l.values, name: String(l.year), mode: "lines", line: { color: col, width: 1.3 },
        opacity: 0.85, hovertemplate: `${l.year}: %{y:.2f}<extra></extra>`, connectgaps: false });
    });
    traces.push({ x, y: s.plus1, name: "Mean + 1 std", mode: "lines", line: { width: 0 }, hoverinfo: "skip", showlegend: false, legendgroup: "band" });
    traces.push({ x, y: s.minus1, name: "Mean ± 1 std", mode: "lines", line: { width: 0 }, fill: "tonexty", legendgroup: "band",
      fillcolor: "rgba(120,120,120,0.15)", hoverinfo: "skip" });
    traces.push({ x, y: s.mean, name: "Mean", mode: "lines", line: { color: "#111", width: 3.5 },
      hovertemplate: "Mean: %{y:.2f}<extra></extra>" });
    const cur = s.lines.find((l) => l.year === s.currentYear);
    if (cur) traces.push({ x, y: cur.values, name: `${cur.year} (current)`, mode: "lines",
      line: { color: "#D62728", width: 3 }, hovertemplate: `${cur.year}: %{y:.2f}<extra></extra>` });
    Plotly.react("chart", traces, {
      margin: { l: 60, r: 20, t: 10, b: 30 }, hovermode: "x unified", plot_bgcolor: "#fff", paper_bgcolor: "#fff",
      font: { family: "Inter, Arial, sans-serif", size: 12, color: "#222" },
      xaxis: { tickformat: "%b", dtick: "M1", showgrid: false, linecolor: "#9CA3AF", hoverformat: "%d %b" },
      yaxis: { title: "Cumulative change", zeroline: true, zerolinecolor: "#9CA3AF", gridcolor: "#EEF0F3" },
      legend: { orientation: "h", x: 0, y: -0.12, font: { size: 11 } },
    }, { responsive: true, displaylogo: false });
  }

  // ---------- data table
  function renderData(t) {
    const show = t.rows.slice(0, 500);
    const f = (x, d = 2) => (typeof x === "number" && isFinite(x) ? x.toFixed(d) : "Error");
    $("datanote").textContent = `(newest ${show.length} of ${t.rows.length.toLocaleString()} rows)`;
    let h = "<table class='dt'><thead><tr><th>Date</th><th>Price</th><th>Day</th><th>Month</th><th>Week</th><th>Year</th><th>Change</th><th>Average</th><th>STD</th><th>Z-score</th><th>Trend</th><th>Detrended</th></tr></thead><tbody>";
    for (const r of show) {
      h += `<tr><td>${r.date.toLocaleDateString("en-GB")}</td><td>${r.price}</td><td>${r.day}</td><td>${r.month}</td>` +
        `<td>${r.date.toLocaleDateString("en-GB", { weekday: "long" })}</td><td>${r.year}</td><td>${f(r.change)}</td><td>${f(r.average)}</td>` +
        `<td>${f(r.std)}</td><td>${f(r.z)}</td><td>${f(r.trend)}</td><td>${f(r.detrended)}</td></tr>`;
    }
    $("datatable").innerHTML = h + "</tbody></table>";
  }

  // ---------- export
  function exportXlsx() {
    if (!last) return;
    const { table: t, grids: g, seasonal: s } = last;
    const wb = XLSX.utils.book_new();
    const gridSheet = (grid, extraRow) => {
      const aoa = [["Day", ...MONTHS], ...grid.map((r, d) => [d + 1, ...r.map((x) => (x === null ? "" : x))])];
      if (extraRow) aoa.push(["Total", ...extraRow]);
      return XLSX.utils.aoa_to_sheet(aoa);
    };
    XLSX.utils.book_append_sheet(wb, gridSheet(g.yearly, g.yearlyTotal), "Yearly accumulation");
    XLSX.utils.book_append_sheet(wb, gridSheet(g.monthly, g.monthlyTotal), "Monthly accumulation");
    XLSX.utils.book_append_sheet(wb, gridSheet(g.avgScaled), "Avg detrend scaled");
    XLSX.utils.book_append_sheet(wb, gridSheet(g.zScaled), "Z-score scaled");
    XLSX.utils.book_append_sheet(wb, gridSheet(g.zScaledSTD), "Z-score scaled STD");
    XLSX.utils.book_append_sheet(wb, gridSheet(g.avgZ), "Average Z");
    XLSX.utils.book_append_sheet(wb, gridSheet(g.avgSTD), "Average STD");
    XLSX.utils.book_append_sheet(wb, gridSheet(g.avgDetrend), "Average detrend");
    XLSX.utils.book_append_sheet(wb, gridSheet(g.count), "Count");
    const so = [["Day of year", ...s.lines.map((l) => l.year), "Mean", "Mean+1std", "Mean-1std"]];
    for (let d = 0; d < 366; d++) so.push([d + 1, ...s.lines.map((l) => l.values[d] ?? ""), s.mean[d] ?? "", s.plus1[d] ?? "", s.minus1[d] ?? ""]);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(so), "Seasonal overlay");
    const data = [["Date","Price","Day","Month","Year","Change","Average","STD","Z-score","Trend","Detrended"]];
    t.rows.forEach((r) => data.push([r.date, r.price, r.day, r.month, r.year, r.change ?? "Error", r.average ?? "Error",
      r.std ?? "Error", r.z ?? "Error", r.trend ?? "Error", r.detrended ?? "Error"]));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(data, { cellDates: true }), "Data");
    const name = ($("ticker").value || "seasonality").replace(/[^\w\- ]+/g, "").trim() || "seasonality";
    XLSX.writeFile(wb, `${name} seasonality.xlsx`);
  }

  // ---------- wiring
  $("file").addEventListener("change", (e) => e.target.files[0] && readFile(e.target.files[0]));
  const drop = $("drop");
  ["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", (e) => e.dataTransfer.files[0] && readFile(e.dataTransfer.files[0]));
  $("sample").addEventListener("click", async () => {
    try {
      const res = await fetch("sample-data.csv");
      fileName = "sample-data.csv";
      loadWorkbook(XLSX.read(await res.text(), { type: "string", raw: true }));
      $("ticker").value = "Sample data (random walk)";
      run();
    } catch (err) { fail("Could not load the sample file."); }
  });
  ["weight", "trend", "stdw", "trendw", "start"].forEach((id) => $(id).addEventListener("change", run));
  ["exclude", "ticker"].forEach((id) => $(id).addEventListener("input", debounce(run, 400)));
  $("export").addEventListener("click", exportXlsx);
  $("series").addEventListener("change", (e) => pick(Number(e.target.value)));
  document.querySelectorAll(".tab").forEach((b) => b.addEventListener("click", () => {
    document.querySelectorAll(".tab").forEach((x) => x.classList.toggle("active", x === b));
    document.querySelectorAll(".tabpane").forEach((p) => (p.hidden = p.id !== "tab-" + b.dataset.tab));
    if (b.dataset.tab === "chart") Plotly.Plots.resize("chart");
  }));
  function debounce(fn, ms) { let t; return () => { clearTimeout(t); t = setTimeout(fn, ms); }; }
})();
