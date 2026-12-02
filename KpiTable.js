/* global tableau */
(function () {
  'use strict';

  const VERSION = 'v11';
  const DATE_PARTS = ['YEAR', 'QUARTER', 'MONTH', 'WEEK', 'DAY', 'HOUR', 'MINUTE', 'SECOND'];
  const TEXT_TYPES = ['string', 'bool', 'date', 'date-time'];
  const LS_KEY = 'kpitable.cfg';

  let statusEl = null;       // looked up in start(), once the page is ready
  let wrapEl = null;
  let lastStatus = '';

  let lastFlat = null;       // one column per field (dimensions + measures), before any pivot
  let lastTable = null;      // what is on screen: lastFlat, or lastFlat pivoted by the Columns choice
  let params = [];           // worksheet parameters
  let paramsNote = '';       // why params are empty, if they are
  let lastRaw = null;        // raw data from Tableau, kept so order changes can be re-applied
  let cfg = { rules: [], headerParams: {}, colFormats: {}, colOrder: [], relevant: [], colDims: [], rowDims: [], rowSort: '' };
  let editHeader = null;     // dynamic column whose parameter list is open in Settings
  let saveMsg = '';
  let saveTimer = null;
  let panelEl = null;
  const listened = {};

  // ---------- helpers ----------
  function setStatus(message) {
    lastStatus = message;
    if (statusEl) statusEl.textContent = message;
  }

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;')
      .replace(/'/g, '&#039;');
  }

  function cellText(dv) {
    if (dv == null) return '';
    if (typeof dv === 'object' && 'formattedValue' in dv) return dv.formattedValue == null ? '' : String(dv.formattedValue);
    if (typeof dv === 'object' && 'value' in dv) return dv.value == null ? '' : String(dv.value);
    return String(dv);
  }

  // Raw numeric value (not the formatted text), so rules compare real numbers.
  function cellNum(dv) {
    if (dv == null) return null;
    const v = (typeof dv === 'object' && 'value' in dv) ? dv.value : dv;
    if (typeof v === 'number') return Number.isFinite(v) ? v : null;
    if (v == null || v === '') return null;
    const n = Number(String(v).replace(/[,\s€$£%]/g, '').replace(/\((.*)\)/, '-$1'));
    return Number.isFinite(n) ? n : null;
  }

  function makeCell(dv) { return { t: cellText(dv), n: cellNum(dv) }; }
  function textCell(t) { return { t: t, n: null }; }

  function columnName(c, i) { return c.fieldName || c.caption || c.name || ('Field ' + (i + 1)); }

  // ---------- Marks card order ----------
  async function getSpecFields(worksheet) {
    try {
      const spec = await worksheet.getVisualSpecificationAsync();
      const marks = spec.marksSpecifications[spec.activeMarksSpecificationIndex];
      const seen = {};
      return (marks.encodings || [])
        .filter((e) => e.field && !seen[e.field.name] && (seen[e.field.name] = true))
        .map((e) => ({ name: e.field.name, role: e.field.role }));
    } catch (err) {
      console.warn('Could not read visual specification', err);
      return [];
    }
  }

  function findSpec(specFields, name) {
    const lower = String(name).toLowerCase();
    const idx = specFields.findIndex((f) => String(f.name).toLowerCase() === lower);
    return idx < 0 ? null : { pos: idx, role: specFields[idx].role };
  }

  function byPos(a, b) { return (a.pos - b.pos) || (a.i - b.i); }

  // ---------- build the wide table ----------
  function normalize(columns, rows, specFields) {
    const names = columns.map(columnName);
    const mnIdx = names.findIndex((n) => n.toLowerCase() === 'measure names');
    const mvIdx = names.findIndex((n) => n.toLowerCase() === 'measure values');
    const pos = (i) => {
      const s = findSpec(specFields, names[i]);
      if (s) return s.pos;
      const m = /^([A-Z]+)\(/i.exec(names[i]);
      const rank = m ? DATE_PARTS.indexOf(m[1].toUpperCase()) : -1;
      return 1e6 + (rank < 0 ? 99 : rank);
    };
    let table;

    if (mnIdx >= 0 && mvIdx >= 0) {
      const dimIdx = names.map((_, i) => ({ i: i, pos: pos(i) }))
        .filter((o) => o.i !== mnIdx && o.i !== mvIdx).sort(byPos).map((o) => o.i);
      const measureOrder = [];
      const groups = new Map();
      rows.forEach((row) => {
        const dims = dimIdx.map((i) => cellText(row[i]));
        const key = JSON.stringify(dims);
        const measure = cellText(row[mnIdx]);
        if (measureOrder.indexOf(measure) === -1) measureOrder.push(measure);
        let g = groups.get(key);
        if (!g) { g = { dims: dims, values: {} }; groups.set(key, g); }
        g.values[measure] = makeCell(row[mvIdx]);
      });
      table = {
        headers: dimIdx.map((i) => names[i]).concat(measureOrder),
        isMeasure: dimIdx.map(() => false).concat(measureOrder.map(() => true)),
        rows: Array.from(groups.values()).map((g) =>
          g.dims.map(textCell).concat(measureOrder.map((m) => (m in g.values ? g.values[m] : textCell('')))))
      };
    } else {
      const dims = [];
      const measures = [];
      columns.forEach((c, i) => {
        const s = findSpec(specFields, names[i]);
        const isDim = s && s.role ? s.role === 'dimension' : TEXT_TYPES.indexOf(c.dataType) >= 0;
        (isDim ? dims : measures).push({ i: i, pos: pos(i) });
      });
      dims.sort(byPos);
      measures.sort(byPos);
      const order = dims.concat(measures).map((o) => o.i);
      const measureSet = {};
      measures.forEach((m) => { measureSet[m.i] = true; });
      table = {
        headers: order.map((i) => names[i]),
        isMeasure: order.map((i) => !!measureSet[i]),
        rows: rows.map((row) => order.map((i) => (measureSet[i] ? makeCell(row[i]) : textCell(cellText(row[i])))))
      };
    }

    return markTotals(table);
  }

  function markTotals(table) {
    table.isTotal = table.rows.map((row) => {
      const label = row.filter((_, i) => !table.isMeasure[i]).map((c) => c.t).join(' ');
      return /(^|\s)(grand\s+total|total)(\s|$)/i.test(label);
    });
    return table;
  }

  // ---------- pivot: dimensions chosen as "Columns" become column headers ----------
  const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  const MONTH_RX = /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?(?:[\s\-'\/,]*(\d{2,4}))?$/i;

  // Sort key for one header value (month names, quarters, numbers, dates); null if not recognizable.
  function partKey(text) {
    const str = String(text).trim();
    let m = MONTH_RX.exec(str);
    if (m) {
      let y = m[2] ? Number(m[2]) : 0;
      if (y && y < 100) y += 2000;
      return y * 12 + MONTHS.indexOf(m[1].toLowerCase());
    }
    m = /^(?:(\d{4})[\s\-]*)?q([1-4])(?:[\s\-]*(\d{4}))?$/i.exec(str);
    if (m) return Number(m[1] || m[3] || 0) * 4 + Number(m[2]);
    if (/^-?\d+(\.\d+)?$/.test(str)) return Number(str);
    const d = Date.parse(str);
    return !Number.isNaN(d) && /\d/.test(str) ? d : null;
  }

  // Keeps Tableau's order unless every header is a recognizable month/quarter/number/date;
  // a "Total" header always goes last.
  function sortGroups(groups) {
    const keyed = groups.map((g, i) => ({
      g: g, i: i, k: g.split(' · ').map(partKey), tot: /(^|\s)total(\s|$)/i.test(g) ? 1 : 0
    }));
    const sortable = keyed.filter((x) => !x.tot).every((x) => x.k.every((v) => v != null));
    const cmp = (a, b) => {
      for (let j = 0; j < a.length; j++) if (a[j] !== b[j]) return a[j] - b[j];
      return 0;
    };
    keyed.sort((a, b) => (a.tot - b.tot) || (sortable && !a.tot ? cmp(a.k, b.k) : 0) || (a.i - b.i));
    return keyed.map((x) => x.g);
  }

  // Which dimensions go across the top. An explicit choice in Settings wins. Without one, a single
  // date-part dimension (MONTH(...), YEAR(...), "Calendar Month") goes to columns when at least one
  // other dimension stays in rows - the usual crosstab layout.
  const DATE_DIM_RX = /^(year|quarter|month|week|day|hour|minute|second)\(|^(calendar\s+)?(month|quarter|year|week|date)$/i;
  function effectiveColDims(flat) {
    if (cfg.colDims.length) return cfg.colDims;
    const dims = flat.headers.filter((_, i) => !flat.isMeasure[i]);
    const dateLike = dims.filter((h) => DATE_DIM_RX.test(h) && cfg.rowDims.indexOf(h) < 0);
    return dateLike.length === 1 && dims.length > 1 ? dateLike : [];
  }

  // Row order: 'asc' / 'desc' sort by the row dimensions left to right (totals last); 'sent' keeps
  // Tableau's order. Default is A-Z when the table is pivoted and Tableau's order otherwise.
  function compareLabels(a, b) {
    const ka = partKey(a);
    const kb = partKey(b);
    if (ka != null && kb != null && ka !== kb) return ka - kb;
    return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' });
  }

  function sortRows(table, mode) {
    if (mode === 'sent') return table;
    markTotals(table);
    const dimIdx = table.headers.map((_, i) => i).filter((i) => !table.isMeasure[i]);
    const dir = mode === 'desc' ? -1 : 1;
    const items = table.rows.map((row, i) => ({ row: row, i: i, tot: table.isTotal[i] ? 1 : 0 }));
    items.sort((x, y) => {
      if (x.tot !== y.tot) return x.tot - y.tot;
      for (let k = 0; k < dimIdx.length; k++) {
        const c = compareLabels(x.row[dimIdx[k]].t, y.row[dimIdx[k]].t);
        if (c) return c * dir;
      }
      return x.i - y.i;
    });
    table.rows = items.map((x) => x.row);
    return markTotals(table);
  }

  // groups[c]: the column-header value a column sits under ('' for row columns).
  // measureOf[c]: the measure (or row dimension) behind column c, used for formats, rules and titles.
  function applyPivot(flat) {
    const colNames = effectiveColDims(flat).filter((h) => {
      const i = flat.headers.indexOf(h);
      return i >= 0 && !flat.isMeasure[i];
    });
    if (!colNames.length) {
      const plain = Object.assign({}, flat, { rows: flat.rows.slice(), groups: flat.headers.map(() => ''), measureOf: flat.headers.slice() });
      return sortRows(plain, cfg.rowSort || 'sent');
    }
    const all = flat.headers.map((_, i) => i);
    const colIdx = all.filter((i) => colNames.indexOf(flat.headers[i]) >= 0);
    const rowIdx = all.filter((i) => !flat.isMeasure[i] && colNames.indexOf(flat.headers[i]) < 0);
    const measIdx = all.filter((i) => flat.isMeasure[i]);

    const rowsMap = new Map();
    let groups = [];
    const seen = {};
    flat.rows.forEach((row) => {
      const rkey = JSON.stringify(rowIdx.map((i) => row[i].t));
      let r = rowsMap.get(rkey);
      if (!r) { r = { dims: rowIdx.map((i) => row[i]), cells: {} }; rowsMap.set(rkey, r); }
      const g = colIdx.map((i) => row[i].t).join(' · ');
      if (!seen[g]) { seen[g] = true; groups.push(g); }
      measIdx.forEach((m) => {
        const k = g + '\u0001' + m;
        if (!(k in r.cells)) r.cells[k] = row[m];
      });
    });
    groups = sortGroups(groups);

    const table = { headers: [], isMeasure: [], groups: [], measureOf: [], rows: [] };
    rowIdx.forEach((i) => {
      table.headers.push(flat.headers[i]); table.isMeasure.push(false); table.groups.push(''); table.measureOf.push(flat.headers[i]);
    });
    groups.forEach((g) => measIdx.forEach((m) => {
      table.headers.push(g + ' · ' + flat.headers[m]); table.isMeasure.push(true); table.groups.push(g); table.measureOf.push(flat.headers[m]);
    }));
    table.rows = Array.from(rowsMap.values()).map((r) =>
      r.dims.concat(groups.reduce((acc, g) => acc.concat(measIdx.map((m) => r.cells[g + '\u0001' + m] || textCell(''))), [])));
    return sortRows(markTotals(table), cfg.rowSort || 'asc');
  }

  function measureCount(table) {
    const seen = {};
    table.measureOf.forEach((m, c) => { if (table.isMeasure[c]) seen[m] = true; });
    return Object.keys(seen).length;
  }

  // One-line title for a column (used in the Excel header and single-row headers).
  function colTitle(table, c) {
    const g = table.groups[c];
    const m = headerLabel(table.measureOf[c]);
    if (!g) return m;
    return measureCount(table) > 1 ? g + ' · ' + m : g;
  }

  // ---------- conditional formatting ----------
  function hexToRgb(h) {
    let s = String(h || '').replace('#', '');
    if (s.length === 3) s = s.split('').map((c) => c + c).join('');
    if (!/^[0-9a-f]{6}$/i.test(s)) return [255, 255, 255];
    const n = parseInt(s, 16);
    return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
  }
  function rgbCss(c) { return 'rgb(' + c.map(Math.round).join(',') + ')'; }
  function mix(a, b, t) { return a.map((x, i) => x + (b[i] - x) * t); }
  function textOn(rgb) {
    return (0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]) / 255 > 0.6 ? '#242238' : '#ffffff';
  }
  function paintRgb(rgb) { return { bg: rgbCss(rgb), fg: textOn(rgb) }; }
  function paintHex(h) { return paintRgb(hexToRgb(h)); }

  function matchStep(s, v) {
    if (s.v === '' || s.v == null) return false;
    const a = Number(s.v);
    if (Number.isNaN(a)) return false;
    switch (s.op) {
      case '>': return v > a;
      case '>=': return v >= a;
      case '<': return v < a;
      case '<=': return v <= a;
      case '=': return v === a;
      case 'between': {
        if (s.v2 === '' || s.v2 == null || Number.isNaN(Number(s.v2))) return false;
        const b = Number(s.v2);
        return v >= Math.min(a, b) && v <= Math.max(a, b);
      }
      default: return false;
    }
  }

  // Returns styles[row][col] = {bg, fg} | null. Later rules override earlier ones.
  function computeStyles(table, rules) {
    const styles = table.rows.map(() => new Array(table.headers.length).fill(null));
    (rules || []).forEach((rule) => {
      table.headers.forEach((h, c) => {
        if (!table.isMeasure[c] || !(rule.column === '*' || rule.column === table.measureOf[c])) return;
        const items = [];
        table.rows.forEach((row, r) => {
          if (table.isTotal[r]) return;
          if (row[c].n != null) items.push({ r: r, v: row[c].n });
        });
        if (!items.length) return;

        if (rule.type === 'topbottom') {
          const n = Math.max(0, Number(rule.n) || 0);
          let count = rule.kind === 'percent' ? Math.ceil(items.length * Math.min(n, 100) / 100) : Math.floor(n);
          count = Math.min(count, items.length);
          if (count < 1) return;
          const bottom = rule.mode === 'bottom';
          const sorted = items.map((x) => x.v).sort((a, b) => (bottom ? a - b : b - a));
          const cutoff = sorted[count - 1];
          const p = paintHex(rule.color);
          items.forEach((it) => { if (bottom ? it.v <= cutoff : it.v >= cutoff) styles[it.r][c] = p; });
        } else if (rule.type === 'scale') {
          let min = Infinity;
          let max = -Infinity;
          items.forEach((it) => { if (it.v < min) min = it.v; if (it.v > max) max = it.v; });
          const lo = hexToRgb(rule.low);
          const hi = hexToRgb(rule.high);
          const mid = rule.useMid ? hexToRgb(rule.mid) : null;
          items.forEach((it) => {
            const t = max === min ? 0.5 : (it.v - min) / (max - min);
            const rgb = mid ? (t < 0.5 ? mix(lo, mid, t * 2) : mix(mid, hi, (t - 0.5) * 2)) : mix(lo, hi, t);
            styles[it.r][c] = paintRgb(rgb);
          });
        } else if (rule.type === 'threshold') {
          items.forEach((it) => {
            for (let k = 0; k < (rule.steps || []).length; k++) {
              if (matchStep(rule.steps[k], it.v)) { styles[it.r][c] = paintHex(rule.steps[k].color); break; }
            }
          });
        }
      });
    });
    return styles;
  }

  // ---------- number formats and column order (saved in settings) ----------
  const FMT_DEFAULT = { type: 'auto', decimals: 2, thousands: true, prefix: '', suffix: '' };

  // Formats the raw number per the column's saved format; null means "use Tableau's own text".
  function formatNumber(n, spec) {
    if (!spec || spec.type === 'auto' || n == null) return null;
    const d = Math.max(0, Math.min(6, Number(spec.decimals) || 0));
    const nf = (v) => new Intl.NumberFormat('en-US', {
      minimumFractionDigits: d, maximumFractionDigits: d, useGrouping: !!spec.thousands
    }).format(v);
    let body;
    if (spec.type === 'percent') {
      body = nf(Math.abs(n) * 100) + '%';
    } else if (spec.type === 'compact') {
      const a = Math.abs(n);
      const unit = [[1e12, 'T'], [1e9, 'B'], [1e6, 'M'], [1e3, 'K']].find((u) => a >= u[0]);
      body = unit ? nf(a / unit[0]) + unit[1] : nf(a);
    } else {
      body = nf(Math.abs(n));
    }
    const neg = n < 0 && /[1-9]/.test(body) ? '-' : '';
    return neg + (spec.prefix || '') + body + (spec.suffix || '');
  }

  function displayText(cell, header) {
    const f = cell.n != null ? formatNumber(cell.n, cfg.colFormats[header]) : null;
    return f == null ? cell.t : f;
  }

  // Puts saved columns first, in saved order; any column not in the saved list keeps its place after them.
  function reorderTable(table, order) {
    if (!order || !order.length) return;
    const cur = table.headers;
    const idx = [];
    order.forEach((h) => {
      const i = cur.indexOf(h);
      if (i >= 0 && idx.indexOf(i) < 0) idx.push(i);
    });
    cur.forEach((_, i) => { if (idx.indexOf(i) < 0) idx.push(i); });
    table.headers = idx.map((i) => cur[i]);
    table.isMeasure = idx.map((i) => table.isMeasure[i]);
    table.rows = table.rows.map((row) => idx.map((i) => row[i]));
  }

  function moveColumn(h, dir) {
    if (!lastFlat) return;
    const cur = lastFlat.headers.slice();
    const i = cur.indexOf(h);
    const j = i + dir;
    if (i < 0 || j < 0 || j >= cur.length) return;
    cur.splice(i, 1);
    cur.splice(j, 0, h);
    cfg.colOrder = cur;
    rebuildTable();
  }

  function rebuildTable() {
    if (!lastRaw) return;
    lastFlat = normalize(lastRaw.columns, lastRaw.rows, lastRaw.specFields);
    reorderTable(lastFlat, cfg.colOrder);
    lastTable = applyPivot(lastFlat);
    drawTable();
  }

  // ---------- header labels from parameters ----------
  // Columns whose name contains "Dynamic" (e.g. "Dynamic Dimension") take the title from
  // the parameter whose name shares the most words with the column name.
  const STOP_WORDS = ['dynamic', 'select', 'selected', 'selector', 'selection', 'pick', 'choose', 'chosen',
    'parameter', 'param', 'by', 'the', 'a', 'of', 'for', 'sel'];
  function words(s) {
    return String(s).toLowerCase().split(/[^a-z0-9]+/)
      .filter((w) => w && STOP_WORDS.indexOf(w) < 0).map((w) => w.replace(/s$/, ''));
  }
  function isDynamicName(name) { return /dynamic/i.test(name); }

  // Parameters that matter for THIS sheet: the ones seen changing together with this sheet's data.
  // Until one has been seen, every workbook parameter is a candidate.
  function sheetParams() {
    const rel = params.filter((p) => cfg.relevant.indexOf(p.name) >= 0);
    return rel.length ? rel : params;
  }

  // Automatic column -> parameter assignment for every "Dynamic" column on this sheet that has no
  // explicit choice: first by shared words, then - only if exactly one column and one parameter
  // are left over - by elimination. A parameter is never given to two columns.
  function autoMap() {
    const map = {};
    if (!lastFlat || !params.length) return map;
    const cols = lastFlat.headers.filter((h) => isDynamicName(h) && !cfg.headerParams[h]);
    const taken = Object.keys(cfg.headerParams).map((k) => cfg.headerParams[k]).filter((x) => x && x !== '__none');
    const pool = sheetParams().filter((p) => taken.indexOf(p.name) < 0);
    const used = {};
    cols.forEach((h) => {
      const cw = words(h);
      let best = null;
      let bestScore = 0;
      let tie = false;
      pool.forEach((p) => {
        if (used[p.name]) return;
        const pw = words(p.name);
        const score = cw.filter((w) => pw.indexOf(w) >= 0).length;
        if (score > bestScore) { best = p; bestScore = score; tie = false; } else if (score > 0 && score === bestScore) tie = true;
      });
      if (best && !tie) { map[h] = best; used[best.name] = true; }
    });
    const restCols = cols.filter((h) => !map[h]);
    const restPool = pool.filter((p) => !used[p.name]);
    if (restCols.length === 1 && restPool.length === 1) map[restCols[0]] = restPool[0];
    return map;
  }

  function autoParam(name) {
    return isDynamicName(name) ? (autoMap()[name] || null) : null;
  }

  function paramFor(name) {
    const o = cfg.headerParams[name];
    if (o === '__none') return null;
    if (o) return params.find((x) => x.name === o) || null;
    return autoParam(name);
  }

  function headerLabel(name) {
    const p = paramFor(name);
    if (!p || !p.currentValue) return name;
    const cv = p.currentValue;
    const text = cv.formattedValue != null && cv.formattedValue !== '' ? cv.formattedValue : cv.value;
    return text == null || text === '' ? name : String(text);
  }

  // ---------- table rendering ----------
  function drawTable() {
    if (!lastTable) return;
    const t = lastTable;
    const styles = computeStyles(t, cfg.rules);
    const grouped = t.groups.some((g) => g);
    let head;
    if (grouped && measureCount(t) > 1) {
      let top = '';
      let sub = '';
      let c = 0;
      while (c < t.headers.length) {
        if (!t.groups[c]) {
          top += '<th rowspan="2">' + escapeHtml(headerLabel(t.measureOf[c])) + '</th>';
          c++;
        } else {
          let n = 1;
          while (c + n < t.headers.length && t.groups[c + n] === t.groups[c]) n++;
          top += '<th class="kpi-group" colspan="' + n + '">' + escapeHtml(t.groups[c]) + '</th>';
          for (let k = c; k < c + n; k++) sub += '<th class="kpi-h2">' + escapeHtml(headerLabel(t.measureOf[k])) + '</th>';
          c += n;
        }
      }
      head = '<tr>' + top + '</tr><tr>' + sub + '</tr>';
    } else {
      head = '<tr>' + t.headers.map((h, c) => '<th>' + escapeHtml(colTitle(t, c)) + '</th>').join('') + '</tr>';
    }
    const body = t.rows.map((row, r) => {
      const cells = row.map((cell, c) => {
        const s = styles[r][c];
        const style = s ? ' style="background:' + s.bg + ';color:' + s.fg + '"' : '';
        return '<td' + style + '>' + escapeHtml(displayText(cell, t.measureOf[c])) + '</td>';
      }).join('');
      return '<tr class="' + (t.isTotal[r] ? 'total-row' : '') + '">' + cells + '</tr>';
    }).join('');
    wrapEl.innerHTML = '<table><thead>' + head + '</thead><tbody>' + body + '</tbody></table>';
    setStatus(VERSION + ' · ' + t.rows.length + ' rows · ' + t.headers.length + ' columns');
  }

  function renderTable(dataTable, specFields) {
    const columns = dataTable.columns || [];
    if (!columns.length) {
      lastTable = null;
      lastFlat = null;
      wrapEl.innerHTML = '<div class="empty"><strong>No fields assigned</strong><span>Drag fields onto the Data tile in the Marks card.</span></div>';
      setStatus('Waiting for fields');
      return;
    }
    lastRaw = { columns: columns, rows: dataTable.data || [], specFields: specFields };
    rebuildTable();
    if (panelEl && !panelEl.hidden) renderPanel();
  }

  // ---------- settings storage ----------
  function loadCfg() {
    let raw = null;
    try { raw = tableau.extensions.settings.get('cfg'); } catch (e) { /* ignore */ }
    if (!raw) { try { raw = localStorage.getItem(LS_KEY); } catch (e) { /* ignore */ } }
    if (raw) {
      try {
        const o = JSON.parse(raw);
        cfg = {
          rules: Array.isArray(o.rules) ? o.rules : [],
          headerParams: o.headerParams || {},
          colFormats: o.colFormats || {},
          colOrder: Array.isArray(o.colOrder) ? o.colOrder : [],
          relevant: Array.isArray(o.relevant) ? o.relevant : [],
          colDims: Array.isArray(o.colDims) ? o.colDims : [],
          rowDims: Array.isArray(o.rowDims) ? o.rowDims : [],
          rowSort: o.rowSort || ''
        };
      } catch (e) { /* ignore bad json */ }
    }
  }

  function saveCfg() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(async () => {
      const json = JSON.stringify(cfg);
      let wb = false;
      let local = false;
      try {
        tableau.extensions.settings.set('cfg', json);
        await tableau.extensions.settings.saveAsync();
        wb = true;
      } catch (e) { console.warn('Workbook settings not saved', e); }
      try { localStorage.setItem(LS_KEY, json); local = true; } catch (e) { /* ignore */ }
      saveMsg = wb ? 'Saved with the workbook.' : (local ? 'Saved in this browser only (not with the workbook).' : 'Not saved: changes last until reload.');
      const el = document.getElementById('kpi-savemsg');
      if (el) el.textContent = saveMsg;
    }, 400);
  }

  // ---------- settings panel ----------
  function uid() { return 'r' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5); }

  function defaultRule(type, column) {
    const base = { id: uid(), column: column || '*', type: type };
    if (type === 'topbottom') return Object.assign(base, { mode: 'top', kind: 'number', n: 3, color: '#c9ebd8' });
    if (type === 'scale') return Object.assign(base, { low: '#f6cdd1', mid: '#ffffff', high: '#c9ebd8', useMid: false });
    return Object.assign(base, { type: 'threshold', steps: [{ op: '<', v: '', v2: '', color: '#f6cdd1' }] });
  }

  function opt(value, label, selected) {
    return '<option value="' + escapeHtml(value) + '"' + (selected ? ' selected' : '') + '>' + escapeHtml(label) + '</option>';
  }

  function ruleHtml(rule, measures) {
    const id = escapeHtml(rule.id);
    const f = (field, extra) => 'data-rule="' + id + '" data-field="' + field + '"' + (extra || '');
    const colOpts = opt('*', 'All measures', rule.column === '*') +
      measures.map((m) => opt(m, m, rule.column === m)).join('') +
      (rule.column !== '*' && measures.indexOf(rule.column) < 0 ? opt(rule.column, rule.column + ' (not on sheet)', true) : '');
    const typeOpts = opt('topbottom', 'Top / bottom', rule.type === 'topbottom') +
      opt('scale', 'Gradual (color scale)', rule.type === 'scale') +
      opt('threshold', 'Thresholds', rule.type === 'threshold');
    let inner = '';

    if (rule.type === 'topbottom') {
      inner = '<div class="kpi-row">' +
        '<select ' + f('mode') + '>' + opt('top', 'Top', rule.mode === 'top') + opt('bottom', 'Bottom', rule.mode === 'bottom') + '</select>' +
        '<input type="number" min="0" class="kpi-num" ' + f('n') + ' value="' + escapeHtml(rule.n) + '">' +
        '<select ' + f('kind') + '>' + opt('number', 'items', rule.kind === 'number') + opt('percent', '%', rule.kind === 'percent') + '</select>' +
        '<input type="color" ' + f('color') + ' value="' + escapeHtml(rule.color) + '"></div>';
    } else if (rule.type === 'scale') {
      inner = '<div class="kpi-row"><label>Low <input type="color" ' + f('low') + ' value="' + escapeHtml(rule.low) + '"></label>' +
        '<label><input type="checkbox" ' + f('useMid') + (rule.useMid ? ' checked' : '') + '> Mid ' +
        '<input type="color" ' + f('mid') + ' value="' + escapeHtml(rule.mid) + '"' + (rule.useMid ? '' : ' disabled') + '></label>' +
        '<label>High <input type="color" ' + f('high') + ' value="' + escapeHtml(rule.high) + '"></label></div>';
    } else {
      inner = (rule.steps || []).map((s, k) => {
        const sf = (field) => 'data-rule="' + id + '" data-step="' + k + '" data-field="' + field + '"';
        return '<div class="kpi-row">' +
          '<select ' + sf('op') + '>' + ['>', '>=', '<', '<=', '=', 'between'].map((o) => opt(o, o, s.op === o)).join('') + '</select>' +
          '<input type="number" step="any" class="kpi-num" ' + sf('v') + ' value="' + escapeHtml(s.v) + '">' +
          (s.op === 'between' ? '<span>and</span><input type="number" step="any" class="kpi-num" ' + sf('v2') + ' value="' + escapeHtml(s.v2) + '">' : '') +
          '<input type="color" ' + sf('color') + ' value="' + escapeHtml(s.color) + '">' +
          '<button class="kpi-x" data-action="del-step" data-rule="' + id + '" data-step="' + k + '" title="Remove threshold">×</button></div>';
      }).join('') +
        '<button class="kpi-link" data-action="add-step" data-rule="' + id + '">+ Add threshold</button>' +
        '<div class="kpi-hint">First matching threshold wins. Values are the raw numbers (10% is 0.1).</div>';
    }

    return '<div class="kpi-rule"><div class="kpi-row">' +
      '<select ' + f('column') + '>' + colOpts + '</select>' +
      '<select ' + f('type') + '>' + typeOpts + '</select>' +
      '<button class="kpi-x" data-action="del-rule" data-rule="' + id + '" title="Remove rule">×</button></div>' + inner + '</div>';
  }

  function renderPanel() {
    if (!panelEl) return;
    const headers = lastFlat ? lastFlat.headers : [];
    const measures = lastFlat ? headers.filter((_, i) => lastFlat.isMeasure[i]) : [];

    const colsHtml = headers.map((h, i) => {
      const hq = escapeHtml(h);
      let fmt = '';
      if (!lastFlat.isMeasure[i]) {
        const onCols = effectiveColDims(lastFlat).indexOf(h) >= 0;
        fmt = '<div class="kpi-row"><label>Show in <select data-col="' + hq + '" data-field="axis">' +
          opt('rows', 'Rows', !onCols) + opt('columns', 'Columns', onCols) + '</select></label></div>';
      } else {
        const sp = Object.assign({}, FMT_DEFAULT, cfg.colFormats[h]);
        const cf = (field) => 'data-col="' + hq + '" data-field="' + field + '"';
        fmt = '<div class="kpi-row"><select ' + cf('type') + '>' +
          opt('auto', 'Format: as Tableau sends it', sp.type === 'auto') + opt('number', 'Number', sp.type === 'number') +
          opt('percent', 'Percent (0.12 shows 12%)', sp.type === 'percent') + opt('compact', 'Compact (1.2K, 3.4M)', sp.type === 'compact') +
          '</select>' + (sp.type === 'auto' ? '' :
            '<select ' + cf('decimals') + '>' + [0, 1, 2, 3, 4, 5, 6].map((d) => opt(String(d), d + ' decimals', Number(sp.decimals) === d)).join('') + '</select>' +
            '<label><input type="checkbox" ' + cf('thousands') + (sp.thousands ? ' checked' : '') + '> 1,000s</label>' +
            '<input type="text" class="kpi-aff" placeholder="prefix" ' + cf('prefix') + ' value="' + escapeHtml(sp.prefix) + '">' +
            '<input type="text" class="kpi-aff" placeholder="suffix" ' + cf('suffix') + ' value="' + escapeHtml(sp.suffix) + '">') + '</div>';
      }
      return '<div class="kpi-rule"><div class="kpi-row"><span class="kpi-col" title="' + hq + '">' + escapeHtml(headerLabel(h)) + '</span>' +
        '<button class="kpi-x" data-action="col-up" data-col="' + hq + '" title="Move left">▲</button>' +
        '<button class="kpi-x" data-action="col-down" data-col="' + hq + '" title="Move right">▼</button></div>' + fmt + '</div>';
    }).join('');

    const rules = cfg.rules.length
      ? cfg.rules.map((r) => ruleHtml(r, measures)).join('')
      : '<div class="kpi-hint">No rules yet. With no rules every value uses the same text color.</div>';

    // Only "Dynamic ..." columns (or ones set up earlier) are listed. A column that already has a
    // parameter shows it as fixed text; the list opens only for an unmatched column or "change".
    const dynCols = headers.filter((h) => isDynamicName(h) || cfg.headerParams[h]);
    let hp;
    if (!params.length) {
      hp = '<div class="kpi-hint">' + escapeHtml(paramsNote || 'No parameters found on this worksheet.') + '</div>';
    } else if (!dynCols.length) {
      hp = '<div class="kpi-hint">No dynamic columns on this sheet. A column whose name contains "Dynamic" automatically shows the selected parameter value as its title.</div>';
    } else {
      hp = dynCols.map((h) => {
        const hq = escapeHtml(h);
        const cur = paramFor(h);
        const own = cfg.headerParams[h] === '__none';
        if ((cur || own) && editHeader !== h) {
          return '<div class="kpi-row"><span class="kpi-col" title="' + hq + '">' + hq + '</span>' +
            '<span class="kpi-fixed">' + (own ? 'own name' : '← ' + escapeHtml(cur.name)) + '</span>' +
            '<button class="kpi-link" data-action="hp-change" data-col="' + hq + '">change</button></div>';
        }
        const pool = sheetParams();
        const list = cur && pool.indexOf(cur) < 0 ? pool.concat([cur]) : pool;
        return '<div class="kpi-row"><span class="kpi-col" title="' + hq + '">' + hq + '</span>' +
          '<select data-hp="' + hq + '">' + opt('', cur ? '— keep ' + cur.name + ' —' : '— choose parameter —', true) +
          list.map((p) => opt(p.name, p.name, false)).join('') + opt('__none', 'No parameter (own name)', false) +
          '</select></div>';
      }).join('') +
        '<div class="kpi-hint">' + (cfg.relevant.length
          ? 'Only parameters that changed this sheet\'s data are listed. <button class="kpi-link" data-action="reset-detected">Reset</button>'
          : 'All workbook parameters are listed. Change the sheet\'s parameter once and the list narrows to what this sheet uses.') + '</div>';
    }

    panelEl.innerHTML =
      '<div class="kpi-panel-head"><strong>Settings</strong><button class="kpi-x" data-action="close" title="Close">×</button></div>' +
      '<h3>Columns: order and number format</h3>' +
      '<div class="kpi-row"><label>Row order <select data-sort="1">' +
      opt('', 'Automatic', !cfg.rowSort) + opt('asc', 'A → Z', cfg.rowSort === 'asc') + opt('desc', 'Z → A', cfg.rowSort === 'desc') +
      opt('sent', 'As Tableau sends it', cfg.rowSort === 'sent') + '</select></label></div>' +
      '<div class="kpi-hint">▲▼ move a column left/right. Choose a format per measure to override Tableau\'s text. ' +
      'Percent multiplies by 100; if your value is already 12.3 for 12.3%, use Number with suffix %.</div>' + colsHtml +
      (cfg.colOrder.length ? '<button class="kpi-link" data-action="reset-order">Reset column order</button>' : '') +
      '<h3>Conditional formatting</h3>' + rules +
      '<button class="kpi-link" data-action="add-rule">+ Add rule</button>' +
      '<h3>Dynamic column titles</h3>' +
      '<div class="kpi-hint">Titles follow the parameter that is currently selected.</div>' + hp +
      '<div class="kpi-hint" id="kpi-savemsg">' + escapeHtml(saveMsg) + '</div>';
  }

  function applyAndSave(rebuildPanel) {
    drawTable();
    if (rebuildPanel) renderPanel();
    saveCfg();
  }

  function onEdit(e) {
    const t = e.target;
    if (!t || !t.dataset) return;
    if (t.dataset.sort !== undefined) {
      cfg.rowSort = t.value;
      if (lastFlat) lastTable = applyPivot(lastFlat);
      applyAndSave(false);
      return;
    }
    if (t.dataset.hp !== undefined) {
      if (t.value) cfg.headerParams[t.dataset.hp] = t.value;
      editHeader = null;
      applyAndSave(true);
      return;
    }
    if (t.dataset.col !== undefined && t.dataset.field) {
      const h = t.dataset.col;
      const f = t.dataset.field;
      if (f === 'axis') {
        // start from what is currently shown, so choosing one dimension keeps the others as they were
        const eff = effectiveColDims(lastFlat).slice();
        const k = eff.indexOf(h);
        if (t.value === 'columns' && k < 0) eff.push(h);
        if (t.value === 'rows' && k >= 0) eff.splice(k, 1);
        cfg.colDims = eff;
        cfg.rowDims = cfg.rowDims.filter((x) => x !== h);
        if (t.value === 'rows') cfg.rowDims.push(h);
        lastTable = applyPivot(lastFlat);
        applyAndSave(true);
        return;
      }
      const cur = Object.assign({}, FMT_DEFAULT, cfg.colFormats[h]);
      cur[f] = t.type === 'checkbox' ? t.checked : (f === 'decimals' ? Number(t.value) : t.value);
      if (cur.type === 'auto') delete cfg.colFormats[h]; else cfg.colFormats[h] = cur;
      applyAndSave(f === 'type');
      return;
    }
    if (!t.dataset.rule) return;
    const idx = cfg.rules.findIndex((r) => r.id === t.dataset.rule);
    if (idx < 0) return;
    const rule = cfg.rules[idx];
    const val = t.type === 'checkbox' ? t.checked : t.value;
    if (t.dataset.step !== undefined) {
      rule.steps[Number(t.dataset.step)][t.dataset.field] = val;
      applyAndSave(t.tagName === 'SELECT');
    } else if (t.dataset.field === 'type') {
      if (val === rule.type) return;
      const fresh = defaultRule(val, rule.column);
      fresh.id = rule.id;
      cfg.rules[idx] = fresh;
      applyAndSave(true);
    } else {
      rule[t.dataset.field] = val;
      applyAndSave(t.tagName === 'SELECT' || t.type === 'checkbox');
    }
  }

  function onClick(e) {
    const t = e.target.closest ? e.target.closest('[data-action]') : null;
    if (!t) return;
    const act = t.dataset.action;
    if (act === 'close') { panelEl.hidden = true; return; }
    if (act === 'hp-change') { editHeader = t.dataset.col; renderPanel(); return; }
    if (act === 'reset-detected') { cfg.relevant = []; applyAndSave(true); return; }
    if (act === 'col-up' || act === 'col-down') { moveColumn(t.dataset.col, act === 'col-up' ? -1 : 1); applyAndSave(true); return; }
    if (act === 'reset-order') { cfg.colOrder = []; rebuildTable(); renderPanel(); saveCfg(); return; }
    if (act === 'add-rule') { cfg.rules.push(defaultRule('topbottom')); applyAndSave(true); return; }
    const idx = cfg.rules.findIndex((r) => r.id === t.dataset.rule);
    if (idx < 0) return;
    if (act === 'del-rule') cfg.rules.splice(idx, 1);
    else if (act === 'add-step') cfg.rules[idx].steps.push({ op: '>', v: '', v2: '', color: '#c9ebd8' });
    else if (act === 'del-step') cfg.rules[idx].steps.splice(Number(t.dataset.step), 1);
    applyAndSave(true);
  }

  function buildChrome() {
    const card = document.querySelector('.table-card');
    const bar = document.createElement('div');
    bar.className = 'kpi-toolbar';
    bar.innerHTML = '<button id="kpi-export-btn" class="kpi-btn">Export to Excel</button>' +
      '<button id="kpi-settings-btn" class="kpi-btn">Settings</button>';
    card.parentNode.insertBefore(bar, card);
    panelEl = document.createElement('aside');
    panelEl.className = 'kpi-panel';
    panelEl.hidden = true;
    document.body.appendChild(panelEl);
    document.getElementById('kpi-export-btn').addEventListener('click', exportXlsx);
    document.getElementById('kpi-settings-btn').addEventListener('click', () => {
      panelEl.hidden = !panelEl.hidden;
      if (!panelEl.hidden) renderPanel();
    });
    panelEl.addEventListener('input', onEdit);
    panelEl.addEventListener('change', onEdit);
    panelEl.addEventListener('click', onClick);
  }

  // ---------- Excel export (minimal .xlsx writer, no external library) ----------
  const CRC_TABLE = (function () {
    const t = [];
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  }());

  function crc32(bytes) {
    let crc = -1;
    for (let i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes[i]) & 255] ^ (crc >>> 8);
    return (crc ^ -1) >>> 0;
  }

  function zipStore(files) {
    const enc = new TextEncoder();
    const u16 = (v) => [v & 255, (v >> 8) & 255];
    const u32 = (v) => [v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >>> 24) & 255];
    const parts = [];
    const central = [];
    let offset = 0;
    files.forEach((f) => {
      const name = enc.encode(f.name);
      const data = enc.encode(f.text);
      const crc = crc32(data);
      const common = [].concat(u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(data.length), u32(data.length), u16(name.length), u16(0));
      const local = new Uint8Array([0x50, 0x4b, 3, 4].concat(common));
      parts.push(local, name, data);
      central.push({ name: name, common: common, offset: offset });
      offset += local.length + name.length + data.length;
    });
    const cdStart = offset;
    let cdSize = 0;
    central.forEach((c) => {
      // central header = sig, version made by, then the shared fields (version needed ... extra len), then comment/disk/attrs/offset
      const hdr = new Uint8Array([0x50, 0x4b, 1, 2].concat(u16(20), c.common, u16(0), u16(0), u16(0), u32(0), u32(c.offset)));
      parts.push(hdr, c.name);
      cdSize += hdr.length + c.name.length;
    });
    const eocd = new Uint8Array([0x50, 0x4b, 5, 6].concat(u16(0), u16(0), u16(files.length), u16(files.length), u32(cdSize), u32(cdStart), u16(0)));
    parts.push(eocd);
    return new Blob(parts, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  function xmlEsc(s) {
    return String(s == null ? '' : s)
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function colLetter(i) {
    let s = '';
    for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    return s;
  }

  function cssToArgb(css) {
    const m = /rgb\((\d+),(\d+),(\d+)\)/.exec(css || '');
    if (!m) return null;
    return 'FF' + [m[1], m[2], m[3]].map((x) => ('0' + Number(x).toString(16)).slice(-2)).join('').toUpperCase();
  }

  function buildXlsx(table) {
    const styles = computeStyles(table, cfg.rules);
    const numFmts = [];          // custom number format codes, ids start at 164
    function fmtId(code) {
      let k = numFmts.indexOf(code);
      if (k < 0) { numFmts.push(code); k = numFmts.length - 1; }
      return 164 + k;
    }
    function excelCode(spec) {
      const q = (x) => (x ? '"' + String(x).replace(/"/g, '""') + '"' : '');
      const d = Math.max(0, Math.min(6, Number(spec.decimals) || 0));
      const base = (spec.thousands ? '#,##0' : '0') + (d ? '.' + '0'.repeat(d) : '') + (spec.type === 'percent' ? '%' : '');
      return q(spec.prefix) + base + q(spec.suffix);
    }
    const fills = [];            // argb strings, index + 3 in the fills list
    const xfs = [];              // {numFmt, fill, font}
    const xfIndex = {};
    // fonts: 0 normal, 1 bold, 2 white, 3 bold white
    xfs.push({ numFmt: 0, fill: 0, font: 0 });            // 0 default
    xfs.push({ numFmt: 0, fill: 2, font: 1 });            // 1 header
    // index space: xfs[0] default, xfs[1] header, then dynamic ones appended by xfId()
    function xfId(numFmt, fillArgb, white, bold) {
      const before = xfs.length;
      let fillId = 0;
      if (fillArgb) {
        let k = fills.indexOf(fillArgb);
        if (k < 0) { fills.push(fillArgb); k = fills.length - 1; }
        fillId = k + 3;
      }
      const fontId = (bold ? 1 : 0) + (white ? 2 : 0);
      const key = numFmt + '|' + fillId + '|' + fontId;
      if (!(key in xfIndex)) { xfs.push({ numFmt: numFmt, fill: fillId, font: fontId }); xfIndex[key] = before; }
      return xfIndex[key];
    }

    // number format per measure column: percent, whole numbers, or two decimals
    const colFmt = table.headers.map((h, c) => {
      if (!table.isMeasure[c]) return 0;
      const spec = cfg.colFormats[table.measureOf[c]];
      if (spec && spec.type !== 'auto') return fmtId(excelCode(spec));
      const nums = table.rows.filter((r, i) => !table.isTotal[i] && r[c].n != null);
      if (!nums.length) return 0;
      if (nums.some((r) => r[c].t.indexOf('%') >= 0)) return 10;
      return nums.every((r) => Number.isInteger(r[c].n)) ? 3 : 4;
    });

    const widths = table.headers.map((h, c) => colTitle(table, c).length);
    const rowsXml = [];
    const headCells = table.headers.map((h, c) =>
      '<c r="' + colLetter(c) + '1" s="1" t="inlineStr"><is><t xml:space="preserve">' + xmlEsc(colTitle(table, c)) + '</t></is></c>').join('');
    rowsXml.push('<row r="1">' + headCells + '</row>');

    table.rows.forEach((row, r) => {
      const cells = row.map((cell, c) => {
        widths[c] = Math.max(widths[c], displayText(cell, table.measureOf[c]).length);
        const st = styles[r][c];
        const s = xfId(table.isMeasure[c] && cell.n != null ? colFmt[c] : 0,
          st ? cssToArgb(st.bg) : null, !!(st && st.fg === '#ffffff'), table.isTotal[r]);
        const ref = colLetter(c) + (r + 2);
        if (table.isMeasure[c] && cell.n != null) return '<c r="' + ref + '" s="' + s + '"><v>' + cell.n + '</v></c>';
        if (cell.t === '') return '<c r="' + ref + '" s="' + s + '"/>';
        return '<c r="' + ref + '" s="' + s + '" t="inlineStr"><is><t xml:space="preserve">' + xmlEsc(cell.t) + '</t></is></c>';
      }).join('');
      rowsXml.push('<row r="' + (r + 2) + '">' + cells + '</row>');
    });

    const cols = widths.map((w, i) =>
      '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + Math.min(40, Math.max(10, w + 2)) + '" customWidth="1"/>').join('');
    const sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
      '<cols>' + cols + '</cols><sheetData>' + rowsXml.join('') + '</sheetData></worksheet>';

    const fillsXml = '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF1EEF9"/><bgColor indexed="64"/></patternFill></fill>' +
      fills.map((a) => '<fill><patternFill patternType="solid"><fgColor rgb="' + a + '"/><bgColor indexed="64"/></patternFill></fill>').join('');
    const xfsXml = xfs.map((x) => '<xf numFmtId="' + x.numFmt + '" fontId="' + x.font + '" fillId="' + x.fill + '" borderId="0" xfId="0"' +
      (x.numFmt ? ' applyNumberFormat="1"' : '') + (x.fill ? ' applyFill="1"' : '') + (x.font ? ' applyFont="1"' : '') + '/>').join('');
    const stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      (numFmts.length ? '<numFmts count="' + numFmts.length + '">' +
        numFmts.map((code, k) => '<numFmt numFmtId="' + (164 + k) + '" formatCode="' + xmlEsc(code) + '"/>').join('') + '</numFmts>' : '') +
      '<fonts count="4"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font>' +
      '<font><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>' +
      '<fills count="' + (3 + fills.length) + '">' + fillsXml + '</fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="' + xfs.length + '">' + xfsXml + '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

    const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    return zipStore([
      { name: '[Content_Types].xml', text: head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>' },
      { name: '_rels/.rels', text: head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
      { name: 'xl/workbook.xml', text: head + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="KPI Table" sheetId="1" r:id="rId1"/></sheets></workbook>' },
      { name: 'xl/_rels/workbook.xml.rels', text: head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
      { name: 'xl/styles.xml', text: stylesXml },
      { name: 'xl/worksheets/sheet1.xml', text: sheet }
    ]);
  }

  function exportXlsx() {
    if (!lastTable) { setStatus('Nothing to export yet'); return; }
    try {
      const blob = buildXlsx(lastTable);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'KPI_table_' + new Date().toISOString().slice(0, 10) + '.xlsx';
      document.body.appendChild(a);
      a.click();
      setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 1500);
      const keep = lastStatus;
      setStatus('Exported ' + lastTable.rows.length + ' rows');
      setTimeout(() => { if (lastStatus.indexOf('Exported') === 0) setStatus(keep); }, 3000);
    } catch (err) {
      console.error(err);
      setStatus('Export failed: ' + (err && err.message ? err.message : err));
    }
  }

  // ---------- learn which parameters belong to this sheet ----------
  // A data change counts for a parameter only when it is the MOST RECENT parameter change and the
  // data followed (or preceded) it within this window, so an unrelated parameter changed just before
  // is not picked up.
  const RELEVANCE_WINDOW = 2500;
  let lastDataChangeAt = 0;
  let lastParam = { name: '', at: 0 };

  function markRelevant(name) {
    if (!name || cfg.relevant.indexOf(name) >= 0) return;
    cfg.relevant.push(name);
    saveCfg();
  }

  function onParamChanged(name) {
    const now = Date.now();
    lastParam = { name: name, at: now };
    if (now - lastDataChangeAt < RELEVANCE_WINDOW) markRelevant(name);
    return refresh();
  }

  function onDataChanged() {
    const now = Date.now();
    lastDataChangeAt = now;
    if (now - lastParam.at < RELEVANCE_WINDOW) markRelevant(lastParam.name);
    return refresh();
  }

  // ---------- Tableau wiring ----------
  async function loadParams(worksheet) {
    try {
      params = await worksheet.getParametersAsync();
      paramsNote = '';
      params.forEach((p) => {
        if (listened[p.name]) return;
        listened[p.name] = true;
        p.addEventListener(tableau.TableauEventType.ParameterChanged, () => onParamChanged(p.name));
      });
    } catch (err) {
      params = [];
      paramsNote = 'Could not read parameters: ' + (err && err.message ? err.message : err);
      console.warn(paramsNote);
    }
  }

  async function refresh() {
    try {
      const worksheet = tableau.extensions.worksheetContent.worksheet;
      await loadParams(worksheet);
      const specFields = await getSpecFields(worksheet);
      const reader = await worksheet.getSummaryDataReaderAsync();
      try {
        renderTable(await reader.getAllPagesAsync(), specFields);
      } finally {
        await reader.releaseAsync();
      }
    } catch (err) {
      console.error(err);
      wrapEl.innerHTML = '<div class="error">Could not read worksheet summary data.\n' +
        escapeHtml(err && err.message ? err.message : err) +
        '\n\nCheck that fields have been assigned to the Data tile and that the extension has permission to access summary data.</div>';
      setStatus('Data error');
    }
  }

  async function start() {
    statusEl = document.getElementById('status');
    wrapEl = document.getElementById('table-wrap');
    try {
      buildChrome();
      if (!window.tableau || !tableau.extensions) {
        setStatus('Preview mode');
        return;
      }
      await tableau.extensions.initializeAsync();
      loadCfg();
      setStatus('Connected to Tableau');
      const worksheet = tableau.extensions.worksheetContent.worksheet;
      worksheet.addEventListener(tableau.TableauEventType.SummaryDataChanged, onDataChanged);
      await refresh();
    } catch (err) {
      console.error(err);
      setStatus('Initialization failed');
      wrapEl.innerHTML = '<div class="error">' + escapeHtml(err && err.message ? err.message : err) + '</div>';
    }
  }

  if (document.readyState === 'complete') start(); else window.addEventListener('load', start);
}());
