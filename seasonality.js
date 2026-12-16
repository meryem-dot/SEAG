/*
 * Seasonality engine – a direct port of the Excel seasonality tool.
 * Works in the browser (window.Seasonality) and in Node (module.exports).
 *
 * Input: array of {date: Date, price: number}, any order.
 * Everything is computed newest-first, exactly like the Bloomberg BDH pull in the sheet.
 */
(function (root) {
  "use strict";

  const DEFAULTS = {
    weight: 1,          // T1
    trendOn: true,      // P1
    excludeYears: [],   // Q1 (the website allows several)
    stdWindow: 22,      // Average / STD window (business days)
    trendWindow: 61,    // Trend window (rows)
  };

  const mean = (a) => a.reduce((s, x) => s + x, 0) / a.length;
  function stdevS(a) {
    if (a.length < 2) return NaN;
    const m = mean(a);
    return Math.sqrt(a.reduce((s, x) => s + (x - m) * (x - m), 0) / (a.length - 1));
  }
  const isNum = (x) => typeof x === "number" && isFinite(x);
  const dayOfYear = (d) =>
    Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(d.getFullYear(), 0, 0)) / 86400000);

  /** Data table: columns AI:AT of the sheet. */
  function buildTable(series, opts) {
    const o = Object.assign({}, DEFAULTS, opts || {});
    const rows = series
      .filter((r) => r && r.date instanceof Date && !isNaN(r.date) && isNum(r.price))
      .sort((a, b) => b.date - a.date);
    const n = rows.length;
    const out = rows.map((r) => ({
      date: r.date, price: r.price,
      day: r.date.getDate(), month: r.date.getMonth() + 1, year: r.date.getFullYear(),
      doy: dayOfYear(r.date),
    }));
    // Change = (P[i] - P[i+1]) * weight. The oldest row has no previous price.
    for (let i = 0; i < n; i++) out[i].change = i + 1 < n ? (out[i].price - out[i + 1].price) * o.weight : null;
    const W = o.stdWindow, T = o.trendWindow;
    for (let i = 0; i < n; i++) {
      const win = [];
      for (let k = i; k < i + W && k < n; k++) if (out[k].change !== null) win.push(out[k].change);
      out[i].average = win.length === W ? mean(win) : null;           // "Error" in the sheet
      out[i].std = win.length === W ? stdevS(win) : null;
      out[i].z = isNum(out[i].average) && out[i].std > 0 && out[i].change !== null
        ? Math.abs(out[i].change - out[i].average) / out[i].std : null;
      if (o.trendOn) {
        out[i].trend = i + T - 1 < n ? ((out[i].price - out[i + T - 1].price) * o.weight) / T : null;
      } else out[i].trend = 0;
      out[i].detrended = out[i].change !== null && out[i].trend !== null ? out[i].change - out[i].trend : null;
    }
    // "Last cell" (S3): the first row whose detrended change is an error. Grids use rows up to and including it.
    let last = out.findIndex((r) => r.detrended === null);
    if (last < 0) last = n - 1;
    return { rows: out, lastIndex: last, opts: o };
  }

  const emptyGrid = (v) => Array.from({ length: 31 }, () => Array(12).fill(v));

  /** All day×month grids, same formulas as the sheet. grid[day-1][month-1]. */
  function buildGrids(table) {
    const { rows, lastIndex, opts } = table;
    const excl = new Set((opts.excludeYears || []).map(Number));
    const buckets = { z: emptyGrid(null).map((r) => r.map(() => [])), std: null, det: null };
    buckets.std = emptyGrid(null).map((r) => r.map(() => []));
    buckets.det = emptyGrid(null).map((r) => r.map(() => []));
    const count = emptyGrid(0);
    for (let i = 0; i <= lastIndex; i++) {
      const r = rows[i];
      if (excl.has(r.year)) continue;
      const d = r.day - 1, m = r.month - 1;
      count[d][m] += 1;
      if (isNum(r.z)) buckets.z[d][m].push(r.z);
      if (isNum(r.std)) buckets.std[d][m].push(r.std);
      if (isNum(r.detrended)) buckets.det[d][m].push(r.detrended);
    }
    const avg = (b) => b.map((row) => row.map((a) => (a.length ? mean(a) : null)));
    const avgZ = avg(buckets.z), avgSTD = avg(buckets.std), avgDetrend = avg(buckets.det);
    const maxCount = Math.max(...count.flat());
    // Scaling = count / MAX(count). Blank averages become 0 (IFERROR(...,0)).
    const scaled = (g) => g.map((row, d) => row.map((v, m) => (isNum(v) && maxCount > 0 ? (v * count[d][m]) / maxCount : 0)));
    const zScaledSTD = scaled(avgSTD), zScaled = scaled(avgZ), avgScaled = scaled(avgDetrend);
    // Monthly accumulation: running total of Average scaled down each month.
    const monthly = emptyGrid(0);
    for (let m = 0; m < 12; m++) for (let d = 0; d < 31; d++) monthly[d][m] = (d ? monthly[d - 1][m] : 0) + avgScaled[d][m];
    const monthlyTotal = monthly[30].slice();
    const monthlyRowAvg = monthly.map((row) => mean(row));
    // Yearly accumulation: each month starts where the previous month ended.
    const yearly = emptyGrid(0);
    for (let m = 0; m < 12; m++) for (let d = 0; d < 31; d++) yearly[d][m] = (m ? yearly[30][m - 1] : 0) + monthly[d][m];
    const yearlyTotal = yearly[30].slice();
    return { count, maxCount, avgZ, avgSTD, avgDetrend, zScaledSTD, zScaled, avgScaled,
             monthly, monthlyTotal, monthlyRowAvg, yearly, yearlyTotal };
  }

  /**
   * Seasonal overlay: cumulative change since 1 January for every year, by day of year (1-366).
   * Same rules as the "Seasonal chart" sheet.
   */
  function buildSeasonal(table, today) {
    const { rows, opts } = table;
    const excl = new Set((opts.excludeYears || []).map(Number));
    const curYear = (today || new Date()).getFullYear();
    const byYear = new Map();
    for (const r of rows) {
      if (r.change === null) continue;             // oldest row has no previous price
      if (!byYear.has(r.year)) byYear.set(r.year, []);
      byYear.get(r.year).push(r);
    }
    const years = [...byYear.keys()].sort((a, b) => a - b);
    const lines = years.map((y) => {
      const rs = byYear.get(y).slice().sort((a, b) => a.doy - b.doy);
      const first = rs[0].doy, last = rs[rs.length - 1].doy;
      const isLeap = new Date(y, 1, 29).getMonth() === 1;
      const endDay = y === curYear || y === years[years.length - 1] ? last : isLeap ? 366 : 365;
      const vals = new Array(366).fill(null);
      let cum = 0, j = 0;
      for (let d = 1; d <= 366; d++) {
        while (j < rs.length && rs[j].doy <= d) { cum += rs[j].change; j++; }
        if (d > endDay) vals[d - 1] = null;
        else if (d < first) vals[d - 1] = first <= 7 ? 0 : null;
        else vals[d - 1] = cum;
      }
      return { year: y, values: vals, first, last, inMean: first <= 7 && !excl.has(y) };
    });
    const meanLine = [], up = [], dn = [];
    for (let d = 0; d < 366; d++) {
      const v = lines.filter((l) => l.inMean && isNum(l.values[d])).map((l) => l.values[d]);
      if (d === 365 || !v.length) { meanLine.push(null); up.push(null); dn.push(null); continue; }
      const m = mean(v), s = v.length > 1 ? stdevS(v) : 0;
      meanLine.push(m); up.push(m + s); dn.push(m - s);
    }
    return { lines, mean: meanLine, plus1: up, minus1: dn, currentYear: curYear };
  }

  /** Read rows from a 2-D array (first sheet of an uploaded file). Finds Date + Price columns. */
  function parseRows(aoa) {
    const norm = (s) => String(s == null ? "" : s).trim().toLowerCase();
    let hdr = -1, dc = 0, pc = 1;
    for (let i = 0; i < Math.min(aoa.length, 20); i++) {
      const row = aoa[i] || [];
      const di = row.findIndex((c) => /^date|^dates$/.test(norm(c)));
      const pi = row.findIndex((c) => /px_last|price|close|last|value/.test(norm(c)));
      if (di >= 0 && pi >= 0) { hdr = i; dc = di; pc = pi; break; }
    }
    const out = [];
    for (let i = hdr + 1; i < aoa.length; i++) {
      const row = aoa[i] || [];
      const date = toDate(row[dc]);
      const price = typeof row[pc] === "number" ? row[pc] : parseFloat(String(row[pc] ?? "").replace(/,/g, ""));
      if (date && isNum(price)) out.push({ date, price });
    }
    return out;
  }

  /**
   * Find every series in a sheet. Handles:
   *  - one Date column + one Price/PX_LAST column (with headers), and
   *  - Bloomberg-style side-by-side pairs: [date, value, date, value, ...] with the
   *    series name above the value column (or above the date column).
   * Returns [{name, rows:[{date, price}]}].
   */
  function parseSeries(aoa) {
    const width = Math.max(0, ...aoa.slice(0, 50).map((r) => (r ? r.length : 0)));
    // first row (within the top 20) that has a date followed by a number
    let first = -1;
    for (let i = 0; i < Math.min(aoa.length, 20) && first < 0; i++) {
      const row = aoa[i] || [];
      for (let c = 0; c + 1 < width; c++) if (toDate(row[c]) && toNumber(row[c + 1]) !== null) { first = i; break; }
    }
    if (first < 0) return [];
    const dataRow = aoa[first] || [];
    const pairs = [];
    for (let c = 0; c + 1 < width; c++) {
      if (toDate(dataRow[c]) && toNumber(dataRow[c + 1]) !== null) { pairs.push(c); c++; }
    }
    // name: look upwards from the data row in the value column, then the date column
    const nameFor = (c, k) => {
      for (let i = first - 1; i >= 0; i--) {
        const row = aoa[i] || [];
        for (const cc of [c + 1, c]) {
          const s = row[cc];
          if (s != null && String(s).trim() && !/^(date|dates|px_last|price|close|last)$/i.test(String(s).trim())) return String(s).trim();
        }
      }
      return pairs.length > 1 ? `Series ${k + 1}` : "Series";
    };
    const out = pairs.map((c, k) => {
      const rows = [];
      for (let i = first; i < aoa.length; i++) {
        const row = aoa[i] || [];
        const date = toDate(row[c]), price = toNumber(row[c + 1]);
        if (date && price !== null) rows.push({ date, price });
      }
      return { name: nameFor(c, k), rows };
    }).filter((s) => s.rows.length > 0);
    if (!out.length) {
      const rows = parseRows(aoa);
      return rows.length ? [{ name: "Series", rows }] : [];
    }
    return out;
  }

  function toNumber(v) {
    if (typeof v === "number") return isFinite(v) ? v : null;
    if (typeof v !== "string" || !v.trim()) return null;
    const x = parseFloat(v.replace(/,/g, ""));
    return isFinite(x) && /^[\s+\-]?[\d.,]+(e[+\-]?\d+)?\s*$/i.test(v) ? x : null;
  }

  function toDate(v) {
    if (v instanceof Date && !isNaN(v)) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
    if (typeof v === "number" && v > 20000 && v < 80000) {            // Excel serial date
      const d = new Date(Date.UTC(1899, 11, 30) + v * 86400000);
      return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
    }
    if (typeof v !== "string") return null;
    const s = v.trim();
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);                     // 2026-10-27
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);           // 27/10/2026 (day first)
    if (m) { const y = +m[3] < 100 ? 2000 + +m[3] : +m[3]; return new Date(y, +m[2] - 1, +m[1]); }
    const t = Date.parse(s);
    return isNaN(t) ? null : new Date(new Date(t).getFullYear(), new Date(t).getMonth(), new Date(t).getDate());
  }

  const api = { DEFAULTS, buildTable, buildGrids, buildSeasonal, parseRows, parseSeries, toDate, dayOfYear };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.Seasonality = api;
})(typeof window !== "undefined" ? window : globalThis);
